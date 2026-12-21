"""
analysis_tabs.py

All the analysis tabs for the dashboard live here, so the main dashboard file
only needs ONE line per tab. Each analysis = one SQL view (the calculation)
+ one render function (just shows the view).

HOW TO ADD THE NEXT ANALYSIS LATER
    1. write render_xxx(conn_str) below
    2. add ("Tab name", render_xxx) to the ANALYSES list at the bottom

pip install streamlit pandas pyodbc openpyxl
"""

import html
import json
import re
from datetime import date
from io import BytesIO
from pathlib import Path

import streamlit as st

import config   # project folders
import ui_kit   # shared KPI cards / helpers (ui_kit.py, same folder)

CACHE_SECONDS = 300      # SQL results are kept for 5 minutes (button reloads now)

# ---- PO register (Excel) settings --------------------------------------
# The PO register is searched in the project's Worksheets folder first, then in the project root.
# Online (Streamlit Cloud) the Excel is NOT uploaded: Publish.bat publishes two small snapshots instead
# (demo_data/po_limits.csv and demo_data/om_sites.csv), and those are used when no Excel file is found.
PO_FILE_NAME    = ""                               # "" = auto-find, or type e.g. "PO_Register.xlsx"
PO_UID_COLUMN   = "Machine"                        # PO column that matches the dashboard UID
PO_LIMIT_COLUMN = "Monthly Breakdown Hour Allowed" # PO column holding the allowed hours
PO_DATE_COLUMN  = "PO Date"                        # optional: if present, newest PO wins
OM_SHEET_NAME   = "O&M sites"                      # PO register tab that lists the O&M sites (column: Site)

# ---- Performance Meter settings ----------------------------------------
TOP_N            = 5     # how many machines in each Top / Worst list
MIN_KM_TO_RANK   = 100   # default: a machine needs at least this many km to be ranked on diesel/km
MIN_HMR_TO_RANK  = 20    # default: a machine needs at least this many running hours to be ranked on diesel/hour
MIN_COVERAGE_PCT = 50    # a machine needs at least this data coverage to be ranked on breakdown
MAX_HOURS_PER_DAY = 24   # a machine cannot run more hours than this per day (safety net for HMR typos)
MATRIX_MONTHS_ON_SCREEN = 3   # Site + Machine matcher: months shown on the page (the CSV always has all months)
EXCEL_AVG_HIGHLIGHT = 15.0   # Excel download: Avg cells above this are shaded red (HMR machines only)
# Machine-wise TARGET diesel average: the office network copy when it can be reached,
# otherwise Worksheets/Avg_Dsl.xlsx inside the project (used by the online app).
_NETWORK_TARGETS = r"\\MANISH\Users\Nitesh\Desktop\WA Folder\Fetch\Avg_Dsl.xlsx"
TARGET_FILE = _NETWORK_TARGETS if Path(_NETWORK_TARGETS).is_file() else str(config.AVG_DIESEL_FILE)
SITE_STATUS_FILE = Path(__file__).with_name("site_status.json")   # saved dehired / rehired dates per site
HIDDEN_SITES_FILE = Path(__file__).with_name("hidden_sites.json") # sites hidden from the matcher table



# ------------------------------------------------------------
# shared helpers
# ------------------------------------------------------------

@st.cache_data(ttl=CACHE_SECONDS, show_spinner="Reading from SQL Server ...")
def load_view(conn_str: str, view_name: str, order_by: str = ""):
    """SELECT * from one SQL view. Cached so the dashboard's 30-second auto
    refresh does not query SQL Server every time."""
    import pandas as pd
    import demo_data

    if demo_data.use_demo():                  # online copy: read CSV, not SQL Server
        return demo_data.read(view_name)
    import pyodbc

    sql = f"SELECT * FROM {view_name}"
    if order_by:
        sql += f" ORDER BY {order_by}"
    conn = pyodbc.connect(conn_str)
    try:
        return pd.read_sql(sql, conn)
    finally:
        conn.close()


def _load(conn_str: str, view_name: str, order_by: str, sql_file: str):
    """Load a view, or show a clear message and return None."""
    try:
        df = load_view(conn_str, view_name, order_by)
    except ImportError as e:
        st.error(f"Missing package: {e}. Run:  pip install pandas pyodbc")
        return None
    except Exception as e:
        st.error(f"Could not read {view_name}: {type(e).__name__}: {e}")
        st.info(f"Check that SQL Server is running and that {sql_file} was run in SSMS.")
        return None
    if df.empty:
        st.warning(f"{view_name} returned no rows.")
        return None
    return df


def _to_numbers(df, columns):
    import pandas as pd
    for c in columns:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


# ------------------------------------------------------------
# PO register helpers (allowed breakdown hours come from the Excel file)
# ------------------------------------------------------------

def _norm_key(x) -> str:
    """'Mundra-Sany-1', 'MUNDRA SANY 1' and 'mundra_sany_1' all become MUNDRASANY1."""
    if x is None or str(x).strip().lower() in ("", "nan", "none"):
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(x).upper())


def _po_candidates():
    """Every PO-looking Excel file, newest first.
    Looked for in Worksheets/ (where PO_Register.xlsx lives now) and then in the project root (the old place).
    (There can be more than one, e.g. the big 36-column PO master AND the small
    Machine / Monthly Breakdown Hour Allowed sheet, so we try them all.)"""
    folders = [Path(config.WORKSHEETS_DIR), Path(__file__).resolve().parent.parent]
    found, seen = [], set()
    for folder in folders:
        if PO_FILE_NAME:
            files = [folder / PO_FILE_NAME]
        elif folder.is_dir():
            files = [p for p in folder.glob("*.xls*")
                     if not p.name.startswith("~$")
                     and re.search(r"(^|[^a-z])po([^a-z]|$)", p.stem.lower())]
        else:
            files = []
        for p in files:
            if p.exists() and str(p.resolve()) not in seen:
                seen.add(str(p.resolve()))
                found.append(p)
    return sorted(found, key=lambda p: p.stat().st_mtime, reverse=True)


def _clean_header(x) -> str:
    """Lower-case, and turn any odd spacing (double, non-breaking, new line) into one space."""
    return re.sub(r"\s+", " ", str(x).replace("\xa0", " ")).strip().lower()


def _is_limit_header(h: str) -> bool:
    # exact match, or any header that mentions both 'breakdown' and 'allowed'
    return h == _clean_header(PO_LIMIT_COLUMN) or ("breakdown" in h and "allowed" in h)


def _merge_repeated_headers(body):
    """A header can repeat once it is lower-cased: your register has 'Machine' (column A, the UID) AND
    'MACHINE' (column F, the machine type), and a few blank columns. pandas then hands back a 2-column
    table instead of one column and the read fails ('expected 1, got 2').
    Keep ONE column per header name: the LEFT-MOST one (column A is the UID; column F is something else,
    so it must never fill gaps in A)."""
    return body.loc[:, ~body.columns.duplicated(keep="first")]


def _read_po_limits(path_str: str):
    """Read one PO file: one row per machine -> allowed breakdown hours (plain function, no Streamlit,
    so export_demo_data.py can use it too)."""
    import pandas as pd

    sheets = pd.read_excel(path_str, sheet_name=None, header=None, dtype=object)
    frames, seen = [], []
    for sheet_name, raw in sheets.items():
        # the header row may not be row 1, so look for it in the first 15 rows
        for i in range(min(len(raw), 15)):
            cells = [_clean_header(v) for v in raw.iloc[i].tolist()]
            if i == 0:
                seen.append(f"{sheet_name}: " + ", ".join(c for c in cells if c and c != "nan")[:150])
            if any(_is_limit_header(c) for c in cells) and _clean_header(PO_UID_COLUMN) in cells:
                body = raw.iloc[i + 1:].copy()
                body.columns = cells
                frames.append(_merge_repeated_headers(body))
                break
    if not frames:
        raise ValueError(f"needs the columns '{PO_UID_COLUMN}' and '{PO_LIMIT_COLUMN}' in one header row. "
                         f"Headers found -> {' | '.join(seen)}")

    po = pd.concat(frames, ignore_index=True)
    uid_col = _clean_header(PO_UID_COLUMN)
    lim_col = next(c for c in po.columns if _is_limit_header(c))

    out = pd.DataFrame({
        "key": po[uid_col].map(_norm_key),
        # "48", 48 or "48 Hrs" all become the number 48
        "Allowed Hours": pd.to_numeric(
            po[lim_col].astype(str).str.extract(r"(\d+(?:\.\d+)?)")[0], errors="coerce"),
    })
    date_col = _clean_header(PO_DATE_COLUMN)
    out["po_date"] = (pd.to_datetime(po[date_col], errors="coerce", dayfirst=True)
                      if date_col in po.columns else pd.NaT)

    out = out[(out["key"] != "") & out["Allowed Hours"].notna()]
    # a machine can appear twice: newest PO date wins; with no date, the lower row wins
    out = out.sort_values("po_date", na_position="first", kind="stable").drop_duplicates("key", keep="last")
    return out[["key", "Allowed Hours"]].reset_index(drop=True)


@st.cache_data(ttl=CACHE_SECONDS, show_spinner="Reading PO register ...")
def load_po_limits(path_str: str, modified: float):
    """Cached read of one PO file. 'modified' is only here so the cache refreshes when the Excel is saved."""
    return _read_po_limits(path_str)


def _read_om_sites(path_str: str):
    """Site names from the O&M tab of one PO file, or None if the file has no such tab."""
    import pandas as pd

    with pd.ExcelFile(path_str) as book:
        wanted = _clean_header(OM_SHEET_NAME)
        sheet = next((n for n in book.sheet_names if _clean_header(n) == wanted), None)
        if sheet is None:
            return None
        raw = book.parse(sheet, header=None, dtype=object)
    for i in range(min(len(raw), 15)):                  # the header row may not be row 1
        cells = [_clean_header(v) for v in raw.iloc[i].tolist()]
        col = next((j for j, c in enumerate(cells) if c in ("site", "sites", "site name")), None)
        if col is not None:
            names = [str(v).strip() for v in raw.iloc[i + 1:, col].dropna()]
            return [n for n in names if n]
    raise ValueError(f"the tab '{sheet}' needs a column headed 'Site'")


@st.cache_data(ttl=CACHE_SECONDS, show_spinner="Reading O&M sites ...")
def load_om_sites(path_str: str, modified: float):
    return _read_om_sites(path_str)


# ---- the online copy: small CSV snapshots made on the office PC by export_demo_data.py -------------
def _snapshot_file(name: str):
    import demo_data
    p = demo_data.DEMO_DIR / name
    return p if p.is_file() else None


def _snapshot_po_limits():
    """(table, caption) from demo_data/po_limits.csv, or (None, "") when it has not been published."""
    import pandas as pd
    p = _snapshot_file("po_limits.csv")
    if p is None:
        return None, ""
    po = pd.read_csv(p)
    po["Allowed Hours"] = pd.to_numeric(po["Allowed Hours"], errors="coerce")
    po["key"] = po["key"].astype(str)
    note = (f"Allowed hours from the PO register snapshot published on "
            f"{pd.Timestamp(p.stat().st_mtime, unit='s'):%d-%b-%Y %H:%M} (refreshed each time Publish.bat runs).")
    return po[["key", "Allowed Hours"]], note


def _snapshot_om_sites():
    """Site names from demo_data/om_sites.csv, or None when it has not been published."""
    import pandas as pd
    p = _snapshot_file("om_sites.csv")
    if p is None:
        return None
    return [str(v).strip() for v in pd.read_csv(p)["Site"].dropna() if str(v).strip()]


def _om_sites():
    """(site names, problem text). The first PO file that has the O&M tab wins."""
    candidates = _po_candidates()
    for cand in candidates:
        try:
            names = load_om_sites(str(cand), cand.stat().st_mtime)
        except Exception as e:
            return [], f"Could not read {cand.name}: {e}"
        if names is not None:
            return names, "" if names else f"The '{OM_SHEET_NAME}' tab in {cand.name} has no sites yet."
    if not candidates:                                   # online copy: use the published snapshot
        names = _snapshot_om_sites()
        if names is not None:
            return names, "" if names else "The published O&M sites list is empty."
    return [], (f"No tab named '{OM_SHEET_NAME}' found in a PO register in {config.WORKSHEETS_DIR}.")


def _apply_po_limits(df):
    """Fill 'Allowed Hours' from the PO register and redo the limit maths.
    Returns (df, unmatched_uids)."""
    import numpy as np
    import pandas as pd

    candidates = _po_candidates()
    po, po_note, problems = None, "", []
    for cand in candidates:                      # first file that has the right columns wins
        try:
            po = load_po_limits(str(cand), cand.stat().st_mtime)
            po_note = (f"Allowed hours read from **{cand.name}** "
                       f"(last saved {pd.Timestamp(cand.stat().st_mtime, unit='s'):%d-%b-%Y %H:%M}).")
            break
        except Exception as e:
            problems.append(f"**{cand.name}**: {e}")
    if po is None and not candidates:            # online copy: the Excel is not uploaded, use the snapshot
        po, po_note = _snapshot_po_limits()
        if po is None:
            st.warning("PO register not found. Put PO_Register.xlsx in the project's Worksheets folder "
                       f"({config.WORKSHEETS_DIR}). On the online copy, run Publish.bat on the office PC "
                       "so that po_limits.csv is published.")
            return df, []
    if po is None:
        st.error("Could not use any PO file:\n\n" + "\n\n".join(problems))
        return df, []

    limits = dict(zip(po["key"], po["Allowed Hours"]))

    def find_limit(uid):
        k = _norm_key(uid)
        # exact match only: "Mundra-Sany-1" must never match "Mundra-Sany-10"
        return limits.get(k, np.nan)

    uid_map = {u: find_limit(u) for u in df["UID"].dropna().unique()}
    from_po = df["UID"].map(uid_map)
    # PO register wins; if a machine is not in it, keep whatever the SQL view had
    df["Allowed Hours"] = from_po.fillna(df["Allowed Hours"])

    # redo the maths, because Allowed Hours has changed
    bd = df["Breakdown Hours"].fillna(0)
    allowed = df["Allowed Hours"]
    ok = allowed > 0
    df["Used %"] = (bd / allowed * 100).where(ok)
    df["Exceeded By Hours"] = (bd - allowed).clip(lower=0).where(ok, 0)
    df["Limit Status"] = np.select(
        [~ok, df["Used %"] > 100, df["Used %"] >= 80],
        ["Limit not set", "Exceeded", "Near limit"],
        default="Within limit",
    )

    st.caption(po_note)
    unmatched = sorted(str(u) for u, v in uid_map.items() if pd.isna(v))
    return df, unmatched


# ------------------------------------------------------------
# ANALYSIS 1 - MACHINE PERFORMANCE  
# ------------------------------------------------------------

def render_machine_performance(conn_str: str):
    import pandas as pd

    ui_kit.inject_css()
    st.markdown('<div class="section-heading">🚜 Machine Performance</div>', unsafe_allow_html=True)
    st.caption(
        "One row per machine: HMR, diesel, fuel use and breakdown hours, with a flag for "
        "what needs attention. Click a row to see that machine month by month."
    )

    df = _load(conn_str, "dbo.vw_monthly_summary", "[Month Start], UID", "step12_dashboard_view.sql")
    if df is None:
        return

    df = df.copy()
    df["Month Start"] = pd.to_datetime(df["Month Start"])
    df["_label"] = df["Month Start"].dt.strftime("%b-%Y")
    months_sorted = sorted(df["Month Start"].unique())
    label_of = {m: pd.Timestamp(m).strftime("%b-%Y") for m in months_sorted}
    month_labels = [label_of[m] for m in months_sorted]

    # ---- filters: month + machine drop-down + reload ----
    f1, f2, f3 = st.columns([2, 2, 1])
    with f1:
        picked = st.multiselect("Month", month_labels, default=month_labels, key="mp_months")
    with f2:
        uid_pick = ui_kit.dropdown("Machine (UID)", df["UID"], key="mp_uid_pick", all_label="All machines")
    with f3:
        st.write("")
        if st.button("Reload from SQL", key="mp_reload", use_container_width=True):
            load_view.clear()
            st.rerun()

    # `base` = UID filter only (so "last month" and the trend line still exist);
    # `view` = UID + month filter (what the table summarises).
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

    picked_months = [m for m in months_sorted if label_of[m] in picked]
    cur_m = picked_months[-1]                       # latest selected month
    earlier = [m for m in months_sorted if m < cur_m]
    prev_m = earlier[-1] if earlier else None       # the month before it

    # ---- machine-wise performance: ONE interactive table, visible straight away ----
    # Alert thresholds - change these three numbers to make the flags stricter or looser.
    HIGH_FUEL_PCT = 25      # "High fuel": LPH is 25 % or more above the fleet average
    DOWNTIME_HOURS = 24     # "Downtime": breakdown hours reach this in the selected months
    LOW_USE_PCT = 50        # "Low use": HMR is below 50 % of the average working machine
    EFFICIENT_FLAGS_BELOW = 2   # "Working efficiently": fewer than this many flags (2 = zero or one flag)

    def _vs(x):
        return f"{'▲' if x >= 0 else '▼'} {abs(x):.0f}%"

    def _positive(frame, column):
        s = pd.to_numeric(frame[column], errors="coerce") if column in frame.columns else pd.Series(float("nan"), index=frame.index)
        return s.where(s > 0)            # 0 / blank = no reading, so it must not pull averages down

    u = view.copy()
    u["_site"] = u["UID"].astype(str).str.split("-").str[0].str.strip()
    u["_hmr"] = _num(u, "Total HMR")
    u["_kmr"] = _num(u, "Total KMR")
    u["_dsl"] = _num(u, "Total Diesel Issued")
    u["_bd"] = u["Total Breakdown"].map(ui_kit.hours_from_value) if "Total Breakdown" in u.columns else 0.0
    u["_lph"] = _positive(u, "Avg Diesel LPH")
    u["_kmpl"] = _positive(u, "Avg KMPL")
    per = u.groupby("UID", as_index=False).agg(
        site=("_site", "first"), hmr=("_hmr", "sum"), kmr=("_kmr", "sum"), dsl=("_dsl", "sum"),
        lph=("_lph", "mean"), kmpl=("_kmpl", "mean"), bd=("_bd", "sum"))

    # ---- alert flags (what management should look at first) ----
    avg_lph = per["lph"].mean()
    working = per.loc[per["hmr"] > 0, "hmr"]
    avg_hmr = working.mean() if len(working) else 0.0
    per["f_fuel"] = (per["lph"] >= avg_lph * (1 + HIGH_FUEL_PCT / 100)) if pd.notna(avg_lph) else False
    per["f_down"] = per["bd"] >= DOWNTIME_HOURS
    per["f_idle"] = (per["hmr"] <= 0) & (per["kmr"] <= 0)
    per["f_low"] = (per["hmr"] > 0) & (per["hmr"] < avg_hmr * LOW_USE_PCT / 100)
    per["_attn"] = per[["f_fuel", "f_down", "f_idle", "f_low"]].sum(axis=1)

    def _status(r):
        tags = []
        if r["f_fuel"]:
            tags.append("⛽ High fuel")
        if r["f_down"]:
            tags.append("🛠️ Downtime")
        if r["f_idle"]:
            tags.append("💤 Idle")
        elif r["f_low"]:
            tags.append("📉 Low use")
        return " · ".join(tags) if tags else "✅ OK"

    per["Status"] = per.apply(_status, axis=1)

    # ---- HMR change vs the previous month (latest selected month) ----
    def _hmr_by_uid(month):
        f = base[base["Month Start"] == month]
        return _num(f, "Total HMR").groupby(f["UID"]).sum()

    cur_h = _hmr_by_uid(cur_m)
    prev_h = _hmr_by_uid(prev_m) if prev_m is not None else None

    def _chg(uid):
        if prev_h is None or uid not in prev_h.index or uid not in cur_h.index or prev_h[uid] <= 0:
            return "-"
        return _vs((cur_h[uid] - prev_h[uid]) / prev_h[uid] * 100)

    per["vs"] = per["UID"].map(_chg)

    # ---- Diesel Trend: compare the latest selected month with the previous calendar month ----
    # Show a simple direction arrow and percentage change instead of an unreadable sparkline.
    def _diesel_by_uid(month):
        if month is None:
            return None
        frame = base[base["Month Start"] == month]
        return _num(frame, "Total Diesel Issued").groupby(frame["UID"]).sum()

    cur_diesel = _diesel_by_uid(cur_m)
    prev_diesel = _diesel_by_uid(prev_m) if prev_m is not None else None

    def _diesel_trend(uid):
        if prev_diesel is None:
            return "— No previous month"
        current = float(cur_diesel.get(uid, 0.0))
        previous = float(prev_diesel.get(uid, 0.0))
        if previous <= 0:
            return "▲ New" if current > 0 else "→ 0%"
        change = (current - previous) / previous * 100
        if abs(change) < 0.5:
            return "→ 0%"
        return f"{'▲' if change > 0 else '▼'} {abs(change):.0f}%"

    per["diesel_trend"] = per["UID"].map(_diesel_trend)

    if "Doc" in u.columns:               # PO number(s) - needs the updated SQL view
        docs = u.groupby("UID")["Doc"].agg(
            lambda s: ", ".join(sorted({str(x).strip() for x in s if str(x).strip() and str(x).lower() != "nan"})))
        per["doc"] = per["UID"].map(docs)

    # ---- four summary cards (display only - they no longer filter the table) ----
    counts = {
        "all": len(per),
        "eff": int((per["_attn"] < EFFICIENT_FLAGS_BELOW).sum()),
        "fuel": int(per["f_fuel"].sum()),
        "down": int(per["f_down"].sum()),
    }
    share = f"{counts['eff'] / counts['all'] * 100:.0f}% of machines" if counts["all"] else ""

    # machines that appear in the selected months but have no entry in the LATEST selected month
    # (Monthly Summary counts only the latest month, so its Machines card can be lower than this one)
    latest_uids = set(base.loc[base["Month Start"] == cur_m, "UID"].astype(str))
    not_in_latest = sorted(set(per["UID"].astype(str)) - latest_uids) if len(picked_months) > 1 else []
    reported_latest = counts["all"] - len(not_in_latest)

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        ui_kit.kpi_card("🚜 All machines", f"{counts['all']:,}",
                        sub=(f"{reported_latest:,} reported in {label_of[cur_m]}" if not_in_latest
                             else "In the selected months"))
    with k2:
        ui_kit.kpi_card("✅ Working efficiently", f"{counts['eff']:,}",
                        sub=f"{share} · fewer than {EFFICIENT_FLAGS_BELOW} flags")
    with k3:
        ui_kit.kpi_card("⛽ High fuel", f"{counts['fuel']:,}", sub=f"LPH {HIGH_FUEL_PCT}%+ above fleet average")
    with k4:
        ui_kit.kpi_card("🛠️ Downtime", f"{counts['down']:,}", sub=f"{DOWNTIME_HOURS} h or more of breakdown")

    if not_in_latest:
        st.caption(
            f"ℹ️ **{counts['all']}** machines appear across the selected months, but only **{reported_latest}** have an "
            f"entry in {label_of[cur_m]}. Monthly Summary counts the latest month only, so it shows {reported_latest}.")
        with st.expander(f"Show the {len(not_in_latest)} machine(s) with no entry in {label_of[cur_m]}"):
            st.write(", ".join(not_in_latest))

    c1, c2 = st.columns([3, 2])
    with c1:
        site_sel = st.multiselect("Site", sorted(per["site"].unique()), key="mach_sites", placeholder="All sites")
    sorts = {
        "⚠️ Needs attention first": (["_attn", "hmr"], [False, False]),
        "Highest HMR": (["hmr"], [False]),
        "Lowest HMR": (["hmr"], [True]),
        "Highest diesel": (["dsl"], [False]),
        "Highest LPH": (["lph"], [False]),
        "Most breakdown hours": (["bd"], [False]),
        "Machine A → Z": (["UID"], [True]),
    }
    with c2:
        sort_label = st.selectbox("Sort by", list(sorts), key="mach_sort")

    shown = per
    if site_sel:
        shown = shown[shown["site"].isin(site_sel)]
    cols_, asc_ = sorts[sort_label]
    shown = shown.sort_values(cols_, ascending=asc_, na_position="last").reset_index(drop=True)

    st.caption(
        f"**{counts['eff']} of {counts['all']}** machines are working efficiently (fewer than {EFFICIENT_FLAGS_BELOW} flags) · "
        f"flags: LPH {HIGH_FUEL_PCT}%+ above fleet average ({avg_lph:.1f} L/h), breakdown ≥ {DOWNTIME_HOURS} h, "
        f"HMR below {LOW_USE_PCT}% of the average working machine ({avg_hmr:,.0f}), or no HMR/KMR at all · "
        f"click a row to see its month-by-month history."
        if pd.notna(avg_lph) else
        f"**{counts['eff']} of {counts['all']}** machines are working efficiently · click a row to see its history.")

    if shown.empty:
        st.info("No machines match the selected Site.")
    else:
        # Keep the management report in the exact default column order requested.
        # KMR remains available in the machine history and monthly detail sections,
        # but is intentionally not shown in this compact performance overview.
        table = pd.DataFrame({
            "Site": shown["site"],
            "Machine": shown["UID"],
            "HMR": shown["hmr"],
            "Diesel (L)": shown["dsl"],
            "Breakdown (h)": shown["bd"],
            "Avg LPH": shown["lph"],
            "Avg KMPL": shown["kmpl"],
            "HMR vs last month": shown["vs"],
            "Diesel Trend": shown["diesel_trend"],
        })
        if "doc" in shown.columns:
            table["Doc"] = shown["doc"]

        cfg = {
            "Site": st.column_config.TextColumn("Site"),
            "Machine": st.column_config.TextColumn("Machine"),
            "HMR": st.column_config.ProgressColumn(
                "HMR", min_value=0, max_value=float(max(per["hmr"].max(), 1)), format="%.0f"),
            "Diesel (L)": st.column_config.ProgressColumn(
                "Diesel (L)", min_value=0, max_value=float(max(per["dsl"].max(), 1)), format="%.0f"),
            "Breakdown (h)": st.column_config.ProgressColumn(
                "Breakdown (h)", min_value=0, max_value=float(max(per["bd"].max(), 1)), format="%.1f"),
            "Avg LPH": st.column_config.NumberColumn(
                "Avg LPH", format="%.1f", help="Diesel litres per hour (hour-based machines)"),
            "Avg KMPL": st.column_config.NumberColumn(
                "Avg KMPL", format="%.1f", help="Kilometres per litre (machines with KMR)"),
            "HMR vs last month": st.column_config.TextColumn(
                "HMR vs last month", help=f"{label_of[cur_m]} compared with the month before"),
            "Diesel Trend": st.column_config.TextColumn(
                "Diesel Trend",
                help=f"Change in diesel issued for {label_of[cur_m]} compared with "
                     f"{label_of[prev_m] if prev_m is not None else 'the previous month'}. "
                     "▲ increased · ▼ decreased · → unchanged."),
        }
        if "Doc" in table.columns:
            cfg["Doc"] = st.column_config.TextColumn(
                "Doc", width="large", help="PO number(s) linked to this machine")

        height = int(min(36 * len(table) + 42, 640))
        machine = None
        try:
            event = st.dataframe(table, hide_index=True, height=height, column_config=cfg,
                                 on_select="rerun", selection_mode="single-row",
                                 key="mach_table", **ui_kit.STRETCH)
            rows = event.selection.rows
            machine = str(table.iloc[rows[0]]["Machine"]) if rows else None
        except TypeError:                   # Streamlit older than 1.35: no row selection
            st.dataframe(table, hide_index=True, height=height, column_config=cfg, **ui_kit.STRETCH)
            pick = st.selectbox("Open machine history", ["—"] + table["Machine"].tolist(), key="mach_pick")
            machine = None if pick == "—" else pick

        d1, d2 = st.columns([1, 3])
        with d1:
            st.download_button(
                "⬇️ Download this table (CSV)",
                table.to_csv(index=False).encode("utf-8-sig"),
                file_name="machine_performance.csv", mime="text/csv", key="mach_download")
        with d2:
            raw_rows = st.checkbox("Show every month as a separate row", key="mach_raw")

        if machine:
            st.markdown(f'<div class="section-heading">📅 {machine} · month by month</div>', unsafe_allow_html=True)
            mh = base[base["UID"] == machine].sort_values("Month Start")
            hist_cols = [c for c in ["Year", "Month", "Total HMR", "Total KMR", "Total Diesel Issued",
                                     "Avg Diesel LPH", "Avg KMPL", "Total Breakdown", "Doc"] if c in mh.columns]
            h1, h2 = st.columns([2, 1])
            with h1:
                st.dataframe(mh[hist_cols].reset_index(drop=True), hide_index=True, **ui_kit.STRETCH)
            with h2:
                chart = pd.DataFrame({"HMR": _num(mh, "Total HMR").values,
                                      "Diesel (L)": _num(mh, "Total Diesel Issued").values},
                                     index=mh["Month Start"].dt.strftime("%b-%Y"))
                st.caption("HMR by month")
                st.bar_chart(chart[["HMR"]])
                st.caption("Diesel (L) by month")
                st.bar_chart(chart[["Diesel (L)"]])

        if raw_rows:
            columns = ["UID", "Year", "Month", "Total HMR", "Total KMR", "Total Diesel Issued",
                       "Avg Diesel LPH", "Avg KMPL", "Total Breakdown"]
            if "Doc" in view.columns:
                columns.append("Doc")
            raw = view[[c for c in columns if c in view.columns]].reset_index(drop=True)
            st.dataframe(raw, hide_index=True, **ui_kit.STRETCH)
            st.download_button("⬇️ Download monthly rows (CSV)", raw.to_csv(index=False).encode("utf-8-sig"),
                               file_name="monthly_summary.csv", mime="text/csv", key="sum_download")


# ------------------------------------------------------------
# ANALYSIS - BREAKDOWN vs ALLOWED LIMIT
# ------------------------------------------------------------

_STATUS_ORDER = {"Exceeded": 0, "Near limit": 1, "Within limit": 2, "Limit not set": 3}
_STATUS_ICON = {
    "Exceeded": "🔴 Exceeded",
    "Near limit": "🟠 Near limit",
    "Within limit": "🟢 Within limit",
    "Limit not set": "⚪ Limit not set",
}


def _mini_card(label, value, sub=""):
    """A small text card for narrow panels: the value wraps instead of being cut off with '...'."""
    st.markdown(
        f"<div style='font-size:0.72rem;letter-spacing:0.04em;text-transform:uppercase;opacity:0.65'>{html.escape(str(label))}</div>"
        f"<div style='font-size:1.15rem;font-weight:700;line-height:1.3;word-break:break-word;margin:2px 0'>{html.escape(str(value))}</div>"
        f"<div style='font-size:0.8rem;opacity:0.7'>{sub}</div>", unsafe_allow_html=True)


def _site_of(uid) -> str:
    """Site = the text before the first '-' in the UID.
    'Mundra-Sany-1' -> 'Mundra', 'BMCT-SANY-8' -> 'BMCT', 'Hind Terminal-Kamlar-Dhirpur' -> 'Hind Terminal'.
    Short names (4 letters or fewer) are shown in capitals, longer ones in Title Case,
    so 'MUNDRA' and 'Mundra' are treated as the same site."""
    seg = re.split(r"\s*-\s*", str(uid).strip(), maxsplit=1)[0].strip()
    if not seg:
        return "Unknown"
    return seg.upper() if len(seg) <= 4 else seg.title()


def render_breakdown_limit(conn_str: str):
    import pandas as pd

    st.markdown('<div class="section-heading">🚨 Breakdown vs Allowed Limit</div>',
                unsafe_allow_html=True)
    st.caption(
        "Is each machine exceeding the breakdown hours it is allowed per month? "
        "Hours above the limit are normally deducted from billing. "
        "Near limit = 80% or more of the allowed hours."
    )

    df = _load(conn_str, "dbo.vw_breakdown_monthly", "[Month Start], UID",
               "analysis_02_breakdown_limit.sql")
    if df is None:
        return

    df = _to_numbers(df, ["Breakdown Hours", "Breakdown Events", "Allowed Hours",
                          "Exceeded By Hours", "Used %"])
    df["Month Start"] = pd.to_datetime(df["Month Start"])

    # allowed hours come from the PO register (Excel on the PC, published snapshot online)
    df, unmatched = _apply_po_limits(df)

    if df["Allowed Hours"].isna().all():
        st.info(
            "No allowed hours found, so every machine shows 'Limit not set'. "
            f"Check that the PO register has the columns '{PO_UID_COLUMN}' and "
            f"'{PO_LIMIT_COLUMN}' filled, then click Reload."
        )
    elif unmatched:
        with st.expander(f"⚠️ {len(unmatched)} machine(s) not found in the PO register"):
            st.write("These show 'Limit not set'. Their UID did not match any "
                     f"'{PO_UID_COLUMN}' in the PO register:")
            st.write(", ".join(unmatched))

    month_labels = (df.sort_values("Month Start")["Month Start"]
                    .dt.strftime("%b-%Y").drop_duplicates().tolist())

    # ---- filters ----
    f1, f2, f3, f4 = st.columns([2, 1, 2, 1])
    with f1:
        picked = st.multiselect("Month", month_labels, default=month_labels, key="bd_months")
    with f2:
        status_pick = st.selectbox("Status", ["All"] + list(_STATUS_ORDER), key="bd_status")
    with f3:
        uid_pick = ui_kit.dropdown("Machine (UID)", df["UID"], key="bd_uid_pick", all_label="All machines")
    with f4:
        st.write("")
        if st.button("Reload from SQL", key="bd_reload", use_container_width=True):
            load_view.clear()
            load_po_limits.clear()
            st.rerun()

    view = df[df["Month Start"].dt.strftime("%b-%Y").isin(picked)]
    if status_pick != "All":
        view = view[view["Limit Status"] == status_pick]
    if uid_pick:
        view = view[view["UID"].astype(str) == uid_pick]

    view = view.copy()
    view["Site"] = view["UID"].map(_site_of)

    # ---- summary cards (one row = one machine in one month) ----
    counts = view["Limit Status"].value_counts()
    k = st.columns(5)
    with k[0], st.container(border=True):
        st.metric("🔴 Exceeded", int(counts.get("Exceeded", 0)))
    with k[1], st.container(border=True):
        st.metric("🟠 Near limit", int(counts.get("Near limit", 0)))
    with k[2], st.container(border=True):
        st.metric("🟢 Within limit", int(counts.get("Within limit", 0)))
    with k[3], st.container(border=True):
        st.metric("⚪ Limit not set", int(counts.get("Limit not set", 0)))
    with k[4], st.container(border=True):
        st.metric("Total excess hours", f"{view['Exceeded By Hours'].sum():.2f}")
    if view.empty:
        st.info("No rows for this selection.")
        return

    # ---- machine-wise overview: select a machine to inspect its daily trend ----
    st.markdown("### Machine-wise breakdown overview")
    st.caption(
        "One row per machine across the selected months. Select a machine to see "
        "its breakdown trend and monthly limit position."
    )

    machine_base = view.copy()
    machine_base["_allowed"] = machine_base["Allowed Hours"].where(machine_base["Allowed Hours"] > 0)
    machine_base["_valid_hours"] = machine_base["Breakdown Hours"].where(
        machine_base["Allowed Hours"] > 0
    )
    machine_base["_exceeded_month"] = (machine_base["Limit Status"] == "Exceeded").astype(int)
    machine_base["_near_month"] = (machine_base["Limit Status"] == "Near limit").astype(int)

    machine_tbl = (
        machine_base.groupby("UID", as_index=False)
        .agg(
            Months=("Month Start", "nunique"),
            Breakdown_Hours=("Breakdown Hours", "sum"),
            Breakdown_Events=("Breakdown Events", "sum"),
            Allowed_Hours=("_allowed", "sum"),
            Valid_Breakdown_Hours=("_valid_hours", "sum"),
            Exceeded_Months=("_exceeded_month", "sum"),
            Near_Limit_Months=("_near_month", "sum"),
            Excess_Hours=("Exceeded By Hours", "sum"),
        )
    )
    machine_tbl["Used %"] = (
        machine_tbl["Valid_Breakdown_Hours"] / machine_tbl["Allowed_Hours"] * 100
    ).where(machine_tbl["Allowed_Hours"] > 0)

    def _machine_status(row):
        if row["Allowed_Hours"] <= 0:
            return "⚪ Limit not set"
        if row["Excess_Hours"] > 0:
            return "🔴 Exceeded"
        if row["Used %"] >= 80:
            return "🟠 Near limit"
        return "🟢 Within limit"

    machine_tbl["Status"] = machine_tbl.apply(_machine_status, axis=1)
    machine_tbl = machine_tbl.sort_values(
        ["Excess_Hours", "Breakdown_Hours", "UID"],
        ascending=[False, False, True],
    ).reset_index(drop=True)

    machine_cfg = {
        "Months": st.column_config.NumberColumn("Months", format="%d"),
        "Breakdown_Hours": st.column_config.NumberColumn("Breakdown hrs", format="%.2f"),
        "Breakdown_Events": st.column_config.NumberColumn("Events", format="%d"),
        "Allowed_Hours": st.column_config.NumberColumn("Allowed hrs", format="%.2f"),
        "Used %": st.column_config.ProgressColumn(
            "Used % of limit",
            format="%.0f%%",
            min_value=0.0,
            max_value=float(max(
                100.0,
                machine_tbl["Used %"].max()
                if machine_tbl["Used %"].notna().any() else 100.0,
            )),
            help="Total breakdown hours divided by total allowed hours across selected months.",
        ),
        "Exceeded_Months": st.column_config.NumberColumn("Exceeded months", format="%d"),
        "Near_Limit_Months": st.column_config.NumberColumn("Near-limit months", format="%d"),
        "Excess_Hours": st.column_config.NumberColumn("Excess hrs", format="%.2f"),
    }

    # ---- machine-wise table and line chart side-by-side ----
    left, right = st.columns([1, 1], gap="large")

    selected_machine = None
    with left:
        st.markdown("### Machine-wise breakdown overview")
        st.caption("Select a machine row to update the line chart.")

        try:
            picked_row = st.dataframe(
                machine_tbl,
                use_container_width=True,
                hide_index=True,
                column_config=machine_cfg,
                on_select="rerun",
                selection_mode="single-row",
                key="bd_machine_table",
                height=440,
            )
            selected_rows = picked_row.selection.rows
            if selected_rows:
                selected_machine = str(machine_tbl.iloc[selected_rows[0]]["UID"])
        except TypeError:  # older Streamlit without dataframe row selection
            st.dataframe(
                machine_tbl,
                use_container_width=True,
                hide_index=True,
                column_config=machine_cfg,
                height=440,
            )
            machine_options = machine_tbl["UID"].astype(str).tolist()
            selected = st.selectbox(
                "Select machine for trend",
                machine_options,
                key="bd_machine_pick",
            )
            selected_machine = selected

    # Show a useful chart immediately; clicking a table row changes the machine.
    if not selected_machine and not machine_tbl.empty:
        selected_machine = str(machine_tbl.iloc[0]["UID"])

    with right:
        st.markdown("### Breakdown trend")
        if selected_machine:
            import altair as alt

            selected_summary = machine_tbl[
                machine_tbl["UID"].astype(str) == selected_machine
            ].iloc[0]

            st.markdown(f"**🚜 {selected_machine}**")
            p1, p2, p3 = st.columns(3)
            with p1, st.container(border=True):
                _mini_card("Breakdown hrs", f"{selected_summary['Breakdown_Hours']:.2f}")
            with p2, st.container(border=True):
                _mini_card("Allowed hrs", f"{selected_summary['Allowed_Hours']:.2f}")
            with p3, st.container(border=True):
                used = selected_summary["Used %"]
                _mini_card("Limit used", f"{used:.0f}%" if pd.notna(used) else "n/a")

            # User-controlled chart time grain: Day or Month.
            # The segmented control acts as a slide/toggle button.
            chart_mode = st.segmented_control(
                "Chart time grain",
                options=["Day", "Month"],
                default="Month",
                key="bd_chart_time_grain",
                label_visibility="collapsed",
                help="Switch the breakdown trend between daily and monthly views.",
            )

            if chart_mode == "Month":
                trend = view[view["UID"].astype(str) == selected_machine].copy()
                trend = (
                    trend.groupby("Month Start", as_index=False)
                    .agg(
                        **{
                            "Breakdown Hours": ("Breakdown Hours", "sum"),
                            "Allowed Hours": ("Allowed Hours", "sum"),
                        }
                    )
                    .sort_values("Month Start")
                )

                if trend.empty:
                    st.info("No monthly breakdown data for this machine.")
                else:
                    trend_long = trend.melt(
                        id_vars=["Month Start"],
                        value_vars=["Breakdown Hours", "Allowed Hours"],
                        var_name="Measure",
                        value_name="Hours",
                    )
                    line = (
                        alt.Chart(trend_long)
                        .mark_line(
                            point=alt.OverlayMarkDef(filled=True, size=65),
                            strokeWidth=3,
                        )
                        .encode(
                            x=alt.X(
                                "Month Start:T",
                                title="Month",
                                axis=alt.Axis(format="%b-%y", labelAngle=0),
                            ),
                            y=alt.Y(
                                "Hours:Q",
                                title="Hours",
                                scale=alt.Scale(domainMin=0),
                            ),
                            color=alt.Color(
                                "Measure:N",
                                title=None,
                                scale=alt.Scale(
                                    domain=["Breakdown Hours", "Allowed Hours"],
                                    range=["#0f766e", "#e09f3e"],
                                ),
                            ),
                            tooltip=[
                                alt.Tooltip("Month Start:T", title="Month", format="%b %Y"),
                                alt.Tooltip("Measure:N", title=""),
                                alt.Tooltip("Hours:Q", format=".2f"),
                            ],
                        )
                        .properties(height=340)
                    )
                    st.altair_chart(line, use_container_width=True)
                    st.caption(
                        "Monthly view: actual breakdown hours compared with allowed hours."
                    )

            elif chart_mode == "Day":
                ev_daily = _load(
                    conn_str,
                    "dbo.vw_breakdown_events",
                    "UID, [Date]",
                    "analysis_02_breakdown_limit.sql",
                )
                if ev_daily is None:
                    st.info("Daily breakdown event data could not be loaded.")
                else:
                    ev_daily["Date"] = pd.to_datetime(ev_daily["Date"], errors="coerce")
                    ev_daily["Month Start"] = pd.to_datetime(
                        ev_daily["Month Start"], errors="coerce"
                    )
                    ev_daily = _to_numbers(ev_daily, ["Breakdown Hours"])
                    ev_daily = ev_daily[
                        (ev_daily["UID"].astype(str) == selected_machine)
                        & (ev_daily["Month Start"].dt.strftime("%b-%Y").isin(picked))
                    ].dropna(subset=["Date"])

                    if ev_daily.empty:
                        st.info(
                            "No daily breakdown events found for this machine "
                            "in the selected month(s)."
                        )
                    else:
                        daily = (
                            ev_daily.groupby("Date", as_index=False)["Breakdown Hours"]
                            .sum()
                            .sort_values("Date")
                        )
                        # Add zero-breakdown dates between the first and last
                        # selected event date to make the daily trend continuous.
                        date_range = pd.date_range(
                            daily["Date"].min().normalize(),
                            daily["Date"].max().normalize(),
                            freq="D",
                        )
                        daily = (
                            daily.set_index("Date")
                            .reindex(date_range, fill_value=0)
                            .rename_axis("Date")
                            .reset_index()
                        )
                        daily["Date"] = pd.to_datetime(daily["Date"])

                        daily_line = (
                            alt.Chart(daily)
                            .mark_line(
                                point=alt.OverlayMarkDef(filled=True, size=45),
                                strokeWidth=2.5,
                                color="#0f766e",
                            )
                            .encode(
                                x=alt.X(
                                    "Date:T",
                                    title="Date",
                                    axis=alt.Axis(format="%d %b", labelAngle=-35),
                                ),
                                y=alt.Y(
                                    "Breakdown Hours:Q",
                                    title="Breakdown hours",
                                    scale=alt.Scale(domainMin=0),
                                ),
                                tooltip=[
                                    alt.Tooltip("Date:T", title="Date", format="%d %b %Y"),
                                    alt.Tooltip(
                                        "Breakdown Hours:Q",
                                        title="Breakdown hours",
                                        format=".2f",
                                    ),
                                ],
                            )
                            .properties(height=340)
                        )
                        st.altair_chart(daily_line, use_container_width=True)
                        st.caption(
                            "Daily view: actual breakdown hours recorded on each date."
                        )

        else:
            st.info("No machine data is available for the selected filters.")

    # ---- machine-wise monthly detail ----
    detail = view if not selected_machine else view[
        view["UID"].astype(str) == selected_machine
    ]
    show = detail.copy()
    show["_order"] = show["Limit Status"].map(_STATUS_ORDER).fillna(9)
    show = show.sort_values(["_order", "Used %", "Breakdown Hours"], ascending=[True, False, False])
    show["Month"] = show["Month Start"].dt.strftime("%b-%Y")
    show["Status"] = show["Limit Status"].map(_STATUS_ICON).fillna(show["Limit Status"])
    show = show[["UID", "Month", "Breakdown Hours", "Allowed Hours", "Exceeded By Hours",
                 "Used %", "Breakdown Events", "Status"]].reset_index(drop=True)

    h1, h2 = st.columns([4, 1])
    with h1:
        where = f" · {selected_machine}" if selected_machine else ""
        st.markdown(f"**Machine-wise monthly detail**{where}  ·  {len(show)} row(s), most serious first")
    with h2:
        st.download_button("⬇️ Download CSV", show.to_csv(index=False).encode("utf-8"),
                           file_name="breakdown_vs_limit.csv", mime="text/csv", key="bd_dl",
                           use_container_width=True)
    st.dataframe(
        show,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Breakdown Hours": st.column_config.NumberColumn("Breakdown Hours", format="%.2f"),
            "Allowed Hours": st.column_config.NumberColumn("Allowed Hours", format="%.2f"),
            "Exceeded By Hours": st.column_config.NumberColumn(
                "Exceeded By (hrs)", format="%.2f", help="Hours above the allowed limit"),
            "Used %": st.column_config.ProgressColumn(
                "Used %", format="%.0f%%", min_value=0.0,
                max_value=float(max(100.0, show["Used %"].max() if show["Used %"].notna().any() else 100.0)),
                help="Breakdown hours / allowed hours. Above 100% = exceeded"),
            "Breakdown Events": st.column_config.NumberColumn("Breakdown Events", format="%d"),
        },
    )

    # ---- which days made up the breakdown ----
    with st.expander("🔧 Breakdown events for a machine (dates and remarks)"):
        with_bd = sorted(detail.loc[detail["Breakdown Events"] > 0, "UID"].astype(str).unique())
        if not with_bd:
            st.success("No breakdown events in the rows shown above.")
        else:
            pick = st.selectbox("Machine", with_bd, key="bd_pick")
            ev2 = _load(conn_str, "dbo.vw_breakdown_events", "UID, [Date]",
                        "analysis_02_breakdown_limit.sql")
            if ev2 is not None:
                ev2["Date"] = pd.to_datetime(ev2["Date"])
                ev2["Month Start"] = pd.to_datetime(ev2["Month Start"])
                ev2 = _to_numbers(ev2, ["Breakdown Hours"])
                ev2 = ev2[(ev2["UID"].astype(str) == pick) &
                          (ev2["Month Start"].isin(detail["Month Start"].unique()))]
                st.write(f"**{len(ev2)}** breakdown(s)  -  total **{ev2['Breakdown Hours'].sum():.2f}** hrs for {pick}")
                st.dataframe(
                    ev2[["Date", "Breakdown Hours", "Start Time", "End Time", "Remark"]].reset_index(drop=True),
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Date": st.column_config.DateColumn("Date", format="DD-MM-YYYY"),
                        "Breakdown Hours": st.column_config.NumberColumn("Hours", format="%.2f"),
                    },
                )


# ------------------------------------------------------------
# PLACEHOLDER LAYOUT (shared by tabs that are planned but not built yet)
# ------------------------------------------------------------

def placeholder_tab(title: str, question: str, planned: list, needs: list):
    """Shows what a tab will contain, so the layout can be agreed before the
    SQL and the real table / charts are written."""
    st.markdown(f'<div class="section-heading">{title}</div>', unsafe_allow_html=True)
    st.info("🚧 Layout placeholder - the SQL calculation and the final table / charts "
            "will be added in the next step.")
    st.markdown("**Question this tab answers**")
    st.write(question)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Planned content**")
        for item in planned:
            st.markdown(f"- {item}")
    with c2:
        st.markdown("**Data needed**")
        for item in needs:
            st.markdown(f"- {item}")


# ------------------------------------------------------------
# ANALYSIS - DIESEL AVERAGE  (HMR machines: litres/hour  |  KMR machines: litres/km)
# ------------------------------------------------------------

_DIESEL_MODES = {
    "🏗️  HMR machines  ·  litres per hour": dict(
        view="dbo.vw_diesel_hmr_monthly", run="Total HMR", run_label="Hours run",
        ratio="Avg ltr/hr", unit="ltr/hr", dec=2, min_default=MIN_HMR_TO_RANK, min_step=10,
        min_label="Min hours to include", inverse=None, file="diesel_avg_hmr.csv",
        about="Litres of diesel issued divided by hours run, for machines with an hour meter "
              "(cranes, forklifts, hysters ...). Lower = less diesel per hour of work."),
    "🚛  KMR machines  ·  litres per km": dict(
        view="dbo.vw_diesel_km_monthly", run="Total KM", run_label="KM run",
        ratio="Avg ltr/km", unit="ltr/km", dec=3, min_default=MIN_KM_TO_RANK, min_step=50,
        min_label="Min km to include", inverse="km / ltr", file="diesel_avg_kmr.csv",
        about="Litres of diesel issued divided by kilometres run, for machines with an odometer "
              "(trucks, trailers ...). Lower = less diesel per kilometre."),
}


def render_diesel_avg(conn_str: str):
    import altair as alt
    import numpy as np
    import pandas as pd

    st.markdown('<div class="section-heading">⛽ Diesel Average</div>', unsafe_allow_html=True)
    choice = st.radio("Machine type", list(_DIESEL_MODES), horizontal=True,
                      key="da_mode", label_visibility="collapsed")
    cfg = _DIESEL_MODES[choice]
    st.caption(cfg["about"] + " Diesel is issued every 3-5 days, so choose more than one month "
               "for a steadier picture.")

    df = _load(conn_str, cfg["view"], "[Month Start], UID", "analysis_05_performance_meter.sql")
    if df is None:
        return
    run = cfg["run"]
    df = _to_numbers(df, [run, "Diesel Issued Ltr"])
    df["Month Start"] = pd.to_datetime(df["Month Start"])
    dropped_hours = 0
    if run == "Total HMR":
        df, dropped_hours = _drop_impossible_hours(df, run)
    month_labels = (df.sort_values("Month Start")["Month Start"]
                    .dt.strftime("%b-%Y").drop_duplicates().tolist())

    # ---- filters ----
    f1, f2, f3, f4, f5 = st.columns([3, 2, 1.2, 2, 1])
    with f1:
        picked = st.multiselect("Month", month_labels, default=month_labels, key="da_months")
    with f2:
        uid_pick = ui_kit.dropdown("Machine (UID)", df["UID"], key="da_uid_pick", all_label="All machines")
    with f3:
        min_run = st.number_input(cfg["min_label"], min_value=0, value=cfg["min_default"],
                                  step=cfg["min_step"], key="da_min_" + cfg["run"],
                                  help="A machine that ran very little but took a diesel fill would "
                                       "look very wasteful, so tiny-run machines are left out.")
    with f4:
        sort_by = st.selectbox("Sort by", ["Highest average first", "Lowest average first", "Machine name"],
                               key="da_sort")
    with f5:
        st.write("")
        if st.button("Reload", key="da_reload", use_container_width=True):
            load_view.clear()
            st.rerun()
    if not picked:
        st.info("Pick at least one month.")
        return

    v = df[df["Month Start"].dt.strftime("%b-%Y").isin(picked)]
    if uid_pick:
        v = v[v["UID"].astype(str) == uid_pick]
    by_month = (v.groupby(["UID", "Month Start"], as_index=False)
                .agg(run=(run, "sum"), ltr=("Diesel Issued Ltr", "sum")))
    tot = by_month.groupby("UID", as_index=False).agg(run=("run", "sum"), ltr=("ltr", "sum"))
    seen = len(tot)
    tot = tot[(tot["run"] >= min_run) & (tot["ltr"] > 0)].copy()
    if tot.empty:
        st.info("No machines to show for this selection. Try more months or a lower minimum.")
        return
    tot["avg"] = tot["ltr"] / tot["run"]
    by_month = by_month[by_month["UID"].isin(tot["UID"])]

    # fleet average per month (all ranked machines together)
    fleet_m = (by_month[(by_month["run"] > 0) & (by_month["ltr"] > 0)]
               .groupby("Month Start", as_index=False).agg(run=("run", "sum"), ltr=("ltr", "sum")))
    fleet_m["avg"] = fleet_m["ltr"] / fleet_m["run"]
    fleet_m = fleet_m.sort_values("Month Start")
    fleet_m["Month"] = fleet_m["Month Start"].dt.strftime("%b-%Y")
    fleet_avg = tot["ltr"].sum() / tot["run"].sum()
    dec = cfg["dec"]

    # ---- KPI cards ----
    best = tot.sort_values(["avg", "UID"]).iloc[0]
    worst = tot.sort_values(["avg", "UID"], ascending=[False, True]).iloc[0]
    k = st.columns(5)
    with k[0], st.container(border=True):
        st.metric("Fleet average", f"{fleet_avg:.{dec}f} {cfg['unit']}")
    with k[1], st.container(border=True):
        if len(fleet_m) >= 2:
            last, prev = fleet_m.iloc[-1], fleet_m.iloc[-2]
            pct = (last["avg"] / prev["avg"] - 1) * 100
            st.metric(f"Latest month ({last['Month']})", f"{last['avg']:.{dec}f} {cfg['unit']}",
                      f"{pct:+.1f}% vs {prev['Month']}", delta_color="inverse")
        else:
            st.metric("Latest month", f"{fleet_m.iloc[-1]['avg']:.{dec}f} {cfg['unit']}")
    with k[2], st.container(border=True):
        st.metric("Machines ranked", len(tot))
    def _kpi_card(label, value, sub=""):
        # plain text card, so a long machine name wraps instead of being cut off with "..."
        st.markdown(
            f"<div style='font-size:0.78rem;letter-spacing:0.04em;text-transform:uppercase;opacity:0.65'>{label}</div>"
            f"<div style='font-size:1.1rem;font-weight:700;line-height:1.3;word-break:break-word;margin:2px 0'>{html.escape(str(value))}</div>"
            f"<div style='font-size:0.85rem;opacity:0.65'>{sub}</div>", unsafe_allow_html=True)

    with k[3], st.container(border=True):
        _kpi_card("🏆 Most efficient", best["UID"], f"{best['avg']:.{dec}f} {cfg['unit']}")
    with k[4], st.container(border=True):
        _kpi_card("⚠️ Highest diesel use", worst["UID"], f"{worst['avg']:.{dec}f} {cfg['unit']}")

    with st.expander("ℹ️ How to read this"):
        st.markdown(
            f"- Lower **{cfg['unit']}** is better.\n"
            "- The average is total litres / total run of all selected months, so a month with more "
            "work counts more.\n"
            "- **Trend** compares a machine's last two selected months: "
            "🔴 ▲ more than 10% more diesel, 🟢 ▼ more than 10% less, ➖ within 10%.\n"
            "- **Click a machine row** to open its month-by-month comparison.\n"
            "- Compare machines of the same kind - a big crane will always burn more than a small forklift."
        )

    # ---- machine table with month-by-month columns ----
    mm = by_month[(by_month["run"] > 0) & (by_month["ltr"] > 0)].copy()
    mm["val"] = mm["ltr"] / mm["run"]
    wide = mm.pivot(index="UID", columns="Month Start", values="val")
    wide = wide.reindex(columns=sorted(wide.columns))
    wide.columns = [d.strftime("%b-%Y") for d in wide.columns]
    table = tot.merge(wide, left_on="UID", right_index=True, how="left")
    month_cols = list(wide.columns)

    if len(month_cols) >= 2:
        a_col, b_col = month_cols[-2], month_cols[-1]
        chg = ((table[b_col] / table[a_col] - 1) * 100).round(1) + 0.0   # + 0.0 avoids '-0.0%'
        table["Trend"] = np.select(
            [chg.isna(), chg > 10, chg < -10],
            ["–", chg.map(lambda x: f"🔴 ▲ {x:+.1f}%"), chg.map(lambda x: f"🟢 ▼ {x:+.1f}%")],
            default=chg.map(lambda x: f"➖ {x:+.1f}%"))

    if sort_by == "Highest average first":
        table = table.sort_values(["avg", "UID"], ascending=[False, True])
    elif sort_by == "Lowest average first":
        table = table.sort_values(["avg", "UID"])
    else:
        table = table.sort_values("UID")
    table = table.reset_index(drop=True)
    table.insert(0, "#", range(1, len(table) + 1))

    table = table.rename(columns={"run": cfg["run_label"], "ltr": "Diesel (ltr)", "avg": cfg["ratio"]})
    if cfg["inverse"]:
        table[cfg["inverse"]] = table[cfg["run_label"]] / table["Diesel (ltr)"]
    ordered = ["#", "UID", cfg["run_label"], "Diesel (ltr)", cfg["ratio"]]
    if cfg["inverse"]:
        ordered.append(cfg["inverse"])
    ordered += month_cols + (["Trend"] if "Trend" in table.columns else [])
    table = table[ordered]

    ccfg = {
        "#": st.column_config.NumberColumn("#", format="%d", width="small"),
        cfg["run_label"]: st.column_config.NumberColumn(cfg["run_label"], format="%.1f"),
        "Diesel (ltr)": st.column_config.NumberColumn("Diesel (ltr)", format="%.1f"),
        cfg["ratio"]: st.column_config.ProgressColumn(
            cfg["ratio"], format=f"%.{dec}f", min_value=0.0, max_value=float(table[cfg["ratio"]].max()),
            help="Total litres / total run for the selected months"),
    }
    if cfg["inverse"]:
        ccfg[cfg["inverse"]] = st.column_config.NumberColumn(cfg["inverse"], format="%.2f")
    for mc in month_cols:
        ccfg[mc] = st.column_config.NumberColumn(mc, format=f"%.{dec}f",
                                                 help=f"{cfg['unit']} in {mc}")

    left, right = st.columns(2)
    sel_uid = None
    with left:
        h1, h2 = st.columns([3, 2])
        with h1:
            st.markdown(f"**Machine-wise diesel average**  ·  {len(table)} machine(s)")
        with h2:
            st.download_button("⬇️ Download CSV", table.to_csv(index=False).encode("utf-8"),
                               file_name=cfg["file"], mime="text/csv", key="da_dl",
                               use_container_width=True)
        st.caption("Click a machine row to open its month-by-month comparison on the right.")
        tbl_height = min(35 * (len(table) + 1) + 3, 420)     # long lists scroll, so the panel stays in view
        try:
            picked_row = st.dataframe(table, use_container_width=True, hide_index=True, column_config=ccfg,
                                      height=tbl_height, on_select="rerun", selection_mode="single-row",
                                      key="da_table_" + cfg["run"])
            rows = picked_row.selection.rows
            if rows:
                sel_uid = table.iloc[rows[0]]["UID"]
        except TypeError:       # older Streamlit without row selection: use a dropdown instead
            st.dataframe(table, use_container_width=True, hide_index=True, column_config=ccfg, height=tbl_height)
            choice = st.selectbox("Open a machine", ["-"] + table["UID"].astype(str).tolist(), key="da_pick")
            sel_uid = None if choice == "-" else choice
        if seen - len(tot):
            st.caption(f"{seen - len(tot)} machine(s) left out: run below {min_run} or no diesel issued in the selected months.")
        if dropped_hours:
            st.caption(f"⚠️ {dropped_hours} machine-month(s) with more hours than the month has were left out "
                       "(an HMR entry problem - check those machines' opening HMR).")

    # ---- machine panel (right, same width as the table): month-by-month comparison ----
    with right:
        if sel_uid is None:
            st.markdown("**Month-by-month comparison**")
            st.info("👈 Click a machine in the table to see its months side by side here.")
        else:
            order = [m for m in month_labels if m in picked]          # chronological
            md = pd.DataFrame({"Month": order})
            mrows = by_month[by_month["UID"] == sel_uid].copy()
            mrows["Month"] = mrows["Month Start"].dt.strftime("%b-%Y")
            md = md.merge(mrows[["Month", "run", "ltr"]], on="Month", how="left")
            md["avg"] = (md["ltr"] / md["run"]).where((md["run"] > 0) & (md["ltr"] > 0))
            overall = float(tot.loc[tot["UID"] == sel_uid, "avg"].iloc[0])
            have = md.dropna(subset=["avg"])

            st.markdown(f"**🔎 {html.escape(str(sel_uid))}**  ·  month-by-month comparison")
            if have.empty:
                st.info("This machine has no month with both run and diesel recorded.")
            else:
                q = st.columns(4)
                lo = have.sort_values("avg").iloc[0]
                hi = have.sort_values("avg", ascending=False).iloc[0]
                with q[0], st.container(border=True):
                    _mini_card("Overall avg", f"{overall:.{dec}f}", cfg["unit"])
                with q[1], st.container(border=True):
                    _mini_card("Best month", f"{lo['avg']:.{dec}f}", f"{lo['Month']}")
                with q[2], st.container(border=True):
                    _mini_card("Highest month", f"{hi['avg']:.{dec}f}", f"{hi['Month']}")
                with q[3], st.container(border=True):
                    if len(have) >= 2:
                        l2, p2 = have.iloc[-1], have.iloc[-2]
                        pct = (l2["avg"] / p2["avg"] - 1) * 100
                        colour = "#dc2626" if pct > 0 else "#16a34a"       # more diesel = red, less = green
                        arrow = "▲" if pct > 0 else "▼"
                        _mini_card("Latest vs previous", f"{l2['avg']:.{dec}f}",
                                   f"<span style='color:{colour};font-weight:600'>{arrow} {pct:+.1f}%</span> vs {p2['Month']}")
                    else:
                        _mini_card("Months with data", len(have))

                base = alt.Chart(md).encode(x=alt.X("Month:N", sort=order, title=None, axis=alt.Axis(labelAngle=0)))
                bars = base.mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4, size=44).encode(
                    y=alt.Y("avg:Q", title=cfg["unit"], scale=alt.Scale(domainMin=0)),
                    color=alt.condition(alt.datum.avg > overall, alt.value("#d97706"), alt.value("#0f766e")),
                    tooltip=[alt.Tooltip("Month:N"),
                             alt.Tooltip("avg:Q", title=cfg["unit"], format=f".{dec}f"),
                             alt.Tooltip("run:Q", title=cfg["run_label"], format=",.1f"),
                             alt.Tooltip("ltr:Q", title="Diesel (ltr)", format=",.1f")])
                labels = base.mark_text(dy=-8, fontWeight="bold").encode(
                    y="avg:Q", text=alt.Text("avg:Q", format=f".{dec}f"))
                rule = (alt.Chart(pd.DataFrame({"y": [overall]}))
                        .mark_rule(strokeDash=[6, 4], color="#64748b").encode(y="y:Q"))
                st.altair_chart((bars + labels + rule).properties(height=230), use_container_width=True)
                st.caption("🟢 Teal bar = at or below this machine's own average, 🟠 amber = above it. "
                           "Dashed line = average of all selected months. No bar = no run or no diesel that month.")

            md_show = md.rename(columns={"run": cfg["run_label"], "ltr": "Diesel (ltr)", "avg": cfg["ratio"]})
            st.dataframe(md_show, use_container_width=True, hide_index=True,
                         height=min(35 * (len(md_show) + 1) + 3, 180), column_config={
                cfg["run_label"]: st.column_config.NumberColumn(cfg["run_label"], format="%.1f"),
                "Diesel (ltr)": st.column_config.NumberColumn("Diesel (ltr)", format="%.1f"),
                cfg["ratio"]: st.column_config.NumberColumn(cfg["ratio"], format=f"%.{dec}f"),
            })


# ------------------------------------------------------------
# Excel-style "Site + Machine" matrix (used by the Diesel Avg: Machine & Site tab)
# ------------------------------------------------------------

# ------------------------------------------------------------
# TARGET DIESEL AVERAGE (machine-wise) - read from Avg_Dsl.xlsx
# ------------------------------------------------------------
_RANGE_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:--|–|—|-|~|to)\s*(\d+(?:\.\d+)?)", re.I)


def _norm_key(text):
    """'Sany RS - 2' and 'SANY-RS-2' become the same key, so small spelling differences still match."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _parse_target(value):
    """One cell -> (lowest, highest) or None. Understands 12--13, 12-13, 12 to 13, 12–13 and a single number
    (a single number means: on target at exactly that value, above it is over target)."""
    import pandas as pd
    if value is None:
        return None
    if not isinstance(value, str):
        if isinstance(value, bool) or pd.isna(value):
            return None
        try:
            v = float(value)
        except (TypeError, ValueError):
            return None            # e.g. Excel turned '12-13' into a date: cannot be read back reliably
        return (v, v) if v > 0 else None
    text = value.strip()
    m = _RANGE_RE.search(text)
    if m:
        lo, hi = float(m.group(1)), float(m.group(2))
        return (min(lo, hi), max(lo, hi))
    try:
        v = float(text)
        return (v, v) if v > 0 else None
    except ValueError:
        return None


def _target_label(lo, hi):
    return f"{lo:g}–{hi:g}" if lo != hi else f"{lo:g}"


def _read_targets(path):
    """Read the target file. Finds the header row (the row that has a 'Machine' heading), then the Site / Machine /
    Target columns by their headings. Accepts one Target column ('12--13') or separate Min and Max columns.
    Returns a dict: ok, error, table (Site, Machine, UID, tmin, tmax + match keys), n, skipped, cols (what was used)."""
    import pandas as pd
    out = {"ok": False, "error": "", "table": None, "n": 0, "skipped": 0, "cols": ""}
    try:
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    except Exception as e:                                   # share not reachable, file open/locked, wrong name ...
        out["error"] = f"{type(e).__name__}: {e}"
        return out

    rows, skipped, notes = [], 0, []
    for sheet, df in sheets.items():
        df = df.dropna(how="all").reset_index(drop=True)
        if df.empty:
            continue
        def is_heading_row(cells):
            """A heading row has at least 2 filled cells and a SHORT cell that says 'machine' (a long title like
            'ALL SITE MACHINE'S PERFORMANCE REPORT' is not a heading)."""
            texts = [str(c).strip() for c in cells if pd.notna(c) and str(c).strip()]
            return len(texts) >= 2 and any("machine" in t.lower() and len(t) <= 25 for t in texts)

        hdr = next((i for i in range(min(15, len(df))) if is_heading_row(df.iloc[i].tolist())), None)
        if hdr is not None:
            heads = [str(c).strip() if pd.notna(c) else "" for c in df.iloc[hdr].tolist()]
            body = df.iloc[hdr + 1:].reset_index(drop=True)
        else:                                                # no heading found: assume Site | Machine | Target
            if df.shape[1] < 3:
                continue
            heads = ["Site", "Machine", "Target"] + [""] * (df.shape[1] - 3)
            body = df
        body.columns = range(len(heads))
        low = [h.lower() for h in heads]

        def find(words, exclude=()):
            for j, h in enumerate(low):
                if any(w in h for w in words) and not any(x in h for x in exclude):
                    return j
            return None

        c_machine = find(["machine"])
        c_site = find(["site"])
        c_uid = next((j for j, h in enumerate(low) if "uid" in h and len(h) <= 20), None)
        c_min = find(["min"], exclude=("machine",))
        c_max = find(["max"])
        c_tgt = find(["target"], exclude=("min", "max"))
        if c_tgt is None and not (c_min is not None and c_max is not None):
            c_tgt = find(["avg", "average", "dsl", "diesel", "lph"], exclude=("min", "max", "machine", "site"))
        if c_tgt is None and not (c_min is not None and c_max is not None):
            for j in range(len(heads)):                      # last resort: the first column that looks like a target
                if j in (c_machine, c_site, c_uid):
                    continue
                vals = body[j].dropna().head(20).tolist()
                if vals and sum(_parse_target(v) is not None for v in vals) >= 0.6 * len(vals):
                    c_tgt = j
                    break
        if c_machine is None or (c_tgt is None and not (c_min is not None and c_max is not None)):
            continue

        site_col = body[c_site].ffill() if c_site is not None else None     # merged Site cells come in blank
        for idx in range(len(body)):
            machine = body.at[idx, c_machine]
            if pd.isna(machine) or not str(machine).strip():
                continue
            if c_tgt is not None:
                rng = _parse_target(body.at[idx, c_tgt])
            else:
                lo, hi = _parse_target(body.at[idx, c_min]), _parse_target(body.at[idx, c_max])
                rng = (lo[0], hi[0]) if lo and hi else None
            if rng is None:
                skipped += 1
                continue
            site = str(site_col.iat[idx]).strip() if site_col is not None and pd.notna(site_col.iat[idx]) else ""
            uid = str(body.at[idx, c_uid]).strip() if c_uid is not None and pd.notna(body.at[idx, c_uid]) else ""
            machine = str(machine).strip()
            rows.append({"Site": site, "Machine": machine, "UID": uid, "tmin": rng[0], "tmax": rng[1],
                         "k_uid": _norm_key(uid) if uid else "",
                         "k_sm": _norm_key(site + machine) if site else "",
                         "k_m": _norm_key(machine)})
        used = [f"Site={heads[c_site]!r}" if c_site is not None else "Site=(none)", f"Machine={heads[c_machine]!r}"]
        used.append(f"Target={heads[c_tgt]!r}" if c_tgt is not None else f"Min={heads[c_min]!r}, Max={heads[c_max]!r}")
        notes.append(f"sheet {sheet!r}: " + ", ".join(used))

    if not rows:
        out["error"] = ("no target values could be read - the file needs a 'Machine' column and a target column "
                        "(like 12--13, or separate Min and Max columns)")
        return out
    out.update(ok=True, table=pd.DataFrame(rows), n=len(rows), skipped=skipped, cols="; ".join(notes))
    return out


@st.cache_data(show_spinner=False)
def _read_targets_cached(path, mtime):
    return _read_targets(path)


def _load_targets(path=TARGET_FILE):
    """Cached read: the file is read again only when it is saved (its modified time changes)."""
    try:
        mtime = Path(path).stat().st_mtime
    except Exception as e:
        return {"ok": False, "error": f"{type(e).__name__}: {e}", "table": None, "n": 0, "skipped": 0, "cols": ""}
    return _read_targets_cached(path, mtime)


def _same_word(a, b):
    """Two words count as the same when equal, a letter swap (Kamlar/Kalmar) or very close (ratio >= 0.8)."""
    from difflib import SequenceMatcher
    if a == b:
        return True
    if len(a) >= 4 and len(b) >= 4:
        return sorted(a) == sorted(b) or SequenceMatcher(None, a, b).ratio() >= 0.8
    return False


def _tok_info(text):
    """-> (words, numbers). 'Reach Stacker' = 'RST', 'Fork Lift' = 'forklift', 'NEW' is ignored, 'SANY-RS-02' and
    'SANY RS - 2' give the same words and the same numbers ({2}); numbers are compared as numbers (03 = 3)."""
    t = str(text).lower()
    t = re.sub(r"reach\s*-?\s*stacker", " rst ", t)
    t = re.sub(r"fork\s*-?\s*lift", " forklift ", t)
    words, nums = [], set()
    for part in re.findall(r"[a-z]+|\d+", t):
        if part.isdigit():
            nums.add(int(part))
        elif part != "new":
            words.append(part)
    return words, nums


def _similarity(a, b):
    """0..1. Numbers must not contradict (SANY-8 vs SANY-9 = 0, RST-6 vs RST-6-2018 is fine); then the share of
    words (site words included) that both names have."""
    (aw, an), (bw, bn) = a, b
    if an and bn and not (an <= bn or bn <= an):
        return 0.0
    if not aw or not bw:
        return 0.0
    used, matched = set(), 0
    for w in aw:
        for j, v in enumerate(bw):
            if j not in used and _same_word(w, v):
                used.add(j)
                matched += 1
                break
    return 2 * matched / (len(aw) + len(bw))


SIMILAR_MIN = 0.70        # a name this similar (and clearly better than the next one) is accepted automatically
SUGGEST_MIN = 0.40        # below SIMILAR_MIN but above this: shown as a suggestion only


def _attach_targets(rows, tgt):
    """Add the target to rows (Site, Machine, UID). Adds: tmin, tmax, thow ('exact' | 'similar' | ''),
    tfile (the file entry used) and tguess (closest file entry when nothing was accepted).
    1) exact: the file's UID column, or Site+Machine written the same way (ignoring capitals, spaces, dashes);
    2) similar: names that differ in spelling (SANY-8 / NEW SANY 8, Reach Stacker-XCMG-1 / XCMG-1 RST,
       Kamlar / Kalmar ...) - accepted only when clearly the best and not contradicted by a number."""
    import numpy as np
    t = tgt["table"].reset_index(drop=True)
    by_uid, by_sm = {}, {}
    for i, r in enumerate(t.itertuples(index=False)):
        if r.k_uid:
            by_uid.setdefault(r.k_uid, i)
        if r.k_sm:
            by_sm.setdefault(r.k_sm, i)
    info = [_tok_info(f"{r.Site} {r.Machine}") for r in t.itertuples(index=False)]
    site_words = [_tok_info(r.Site)[0] for r in t.itertuples(index=False)]
    label = lambda i: f"{t.at[i, 'Site']} / {t.at[i, 'Machine']} ({_target_label(t.at[i, 'tmin'], t.at[i, 'tmax'])})"

    out = rows.copy().reset_index(drop=True)
    tmin, tmax, how, used, guess = [], [], [], [], []
    for site, machine, uid in zip(out["Site"], out["Machine"], out["UID"]):
        ku = _norm_key(uid)
        idx = by_uid.get(ku)
        if idx is None:
            idx = by_sm.get(_norm_key(site) + _norm_key(machine))
        if idx is None:
            idx = by_sm.get(ku)
        h = "exact" if idx is not None else ""
        gtxt = ""
        if idx is None:
            mine = _tok_info(f"{site} {machine}")
            my_site = _tok_info(site)[0]
            cands = []
            for i in range(len(t)):
                pure = _similarity(mine, info[i])
                if pure <= 0:
                    continue
                same_site = any(_same_word(a_, b_) for a_ in my_site for b_ in site_words[i])
                same_nums = bool(mine[1]) and mine[1] == info[i][1]
                # the bonus only helps ORDER the candidates (and decide what to suggest); acceptance uses `pure`
                cands.append((pure + (0.05 if same_site else 0) + (0.10 if same_nums else 0), pure, i, same_site))
            cands.sort(reverse=True)
            if cands:
                rank, pure, bi, same_site = cands[0]
                second = cands[1][1] if len(cands) > 1 else 0.0
                same_target = len(cands) > 1 and (t.at[cands[1][2], "tmin"], t.at[cands[1][2], "tmax"]) == \
                    (t.at[bi, "tmin"], t.at[bi, "tmax"])
                if pure >= SIMILAR_MIN and (pure - second >= 0.10 or same_target):
                    idx, h = bi, "similar"
                elif rank >= SUGGEST_MIN and (same_site or pure >= 0.60):
                    gtxt = label(bi)
        tmin.append(t.at[idx, "tmin"] if idx is not None else np.nan)
        tmax.append(t.at[idx, "tmax"] if idx is not None else np.nan)
        how.append(h)
        used.append(f"{t.at[idx, 'Site']} / {t.at[idx, 'Machine']}" if idx is not None else "")
        guess.append(gtxt)
    out["tmin"], out["tmax"], out["thow"], out["tfile"], out["tguess"] = tmin, tmax, how, used, guess
    return out


def _target_map(rows):
    """{UID: (lowest, highest)} for the rows that have a target."""
    import pandas as pd
    return {u: (lo, hi) for u, lo, hi in zip(rows["UID"], rows["tmin"], rows["tmax"]) if pd.notna(lo)}


_MATRIX_CSS = """
<style>
.dsc-wrap{--dsc-bg:var(--background-color,#ffffff);--dsc-head:var(--secondary-background-color,#eef1f5);
          overflow:auto;max-height:68vh;border:1px solid rgba(128,128,128,.35);border-radius:12px;
          box-shadow:0 2px 10px rgba(15,23,42,.06)}
.dsc-tbl{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%;font-size:13px;
         font-variant-numeric:tabular-nums}
.dsc-tbl th,.dsc-tbl td{box-sizing:border-box;padding:7px 12px;white-space:nowrap;text-align:right;
         border-bottom:1px solid rgba(128,128,128,.18);border-right:1px solid rgba(128,128,128,.12)}
@media (prefers-color-scheme: dark){
  .dsc-wrap{--dsc-bg:var(--background-color,#0e1117);--dsc-head:var(--secondary-background-color,#262730)}
}
/* header: two sticky rows, month groups in alternating tints so each month reads as one block */
.dsc-tbl thead th{position:sticky;z-index:3;background-color:var(--dsc-head);
         box-shadow:0 1px 0 rgba(128,128,128,.35);
         text-align:center;font-weight:700;height:34px}
.dsc-tbl thead tr.r1 th{top:0}
.dsc-tbl thead tr.r2 th{top:34px;font-size:11.5px;font-weight:600;opacity:.92}
.dsc-tbl thead th.m1{background-image:linear-gradient(rgba(100,116,139,.10),rgba(100,116,139,.10))}
.dsc-tbl thead th.pd{background-image:linear-gradient(rgba(22,139,145,.22),rgba(22,139,145,.22));
         border-bottom:2px solid #168b91}
/* Site + Machine stay in view while you scroll sideways */
.dsc-tbl .c1,.dsc-tbl .c2{position:sticky;text-align:left;overflow:hidden;text-overflow:ellipsis;
         background-color:var(--dsc-bg);z-index:2}
.dsc-tbl .c1{left:0;width:150px;min-width:150px;max-width:150px}
.dsc-tbl .c2{left:150px;width:190px;min-width:190px;max-width:190px;border-right:2px solid rgba(128,128,128,.4)}
/* phones: the two frozen columns were 340px wide and filled the whole screen */
@media (max-width: 768px){
  .dsc-wrap .dsc-tbl{font-size:11.5px}
  .dsc-wrap .dsc-tbl th,.dsc-wrap .dsc-tbl td{padding:6px 7px}
  .dsc-wrap .dsc-tbl .c1{width:78px;min-width:78px;max-width:78px;white-space:normal}
  .dsc-wrap .dsc-tbl .c2{left:78px;width:98px;min-width:98px;max-width:98px;white-space:normal}
}
.dsc-tbl thead th.c1,.dsc-tbl thead th.c2{z-index:5;background-color:var(--dsc-head)}
.dsc-tbl td.c1{font-weight:700}      /* every site cell looks the same: dark and bold */
.dsc-tbl td.c1 a{color:#1d4ed8;text-decoration:underline}
@media (prefers-color-scheme: dark){.dsc-tbl td.c1 a{color:#93c5fd}}
.dsc-tbl .st{display:block;font-size:11px;white-space:normal}
.dsc-tbl .st.dehired{color:#dc2626}
.dsc-tbl .st.rehired{color:#16a34a}
.dsc-tbl .g{border-left:2px solid rgba(128,128,128,.35)}
.dsc-tbl tr.sf td{border-top:2px solid rgba(128,128,128,.35)}
/* values */
.dsc-tbl td.avg{font-weight:700}
.dsc-tbl td.nil{opacity:.4;text-align:center}
.dsc-tbl td.hi{background-image:linear-gradient(rgba(239,68,68,.17),rgba(239,68,68,.17))}
.dsc-tbl td.lo{background-image:linear-gradient(rgba(34,197,94,.17),rgba(34,197,94,.17))}
.dsc-tbl td.mid{background-image:linear-gradient(rgba(245,158,11,.24),rgba(245,158,11,.24))}
.dsc-tbl .tg{text-align:center;min-width:96px;font-weight:600}
.dsc-tbl td.tg.nil{font-weight:400}
.dsc-tbl td.pd{background-image:linear-gradient(rgba(22,139,145,.08),rgba(22,139,145,.08))}
.dsc-tbl td.up{color:#dc2626;font-weight:700;text-align:center}
.dsc-tbl td.down{color:#16a34a;font-weight:700;text-align:center}
.dsc-tbl td.flat{opacity:.65;text-align:center}
/* row highlight under the mouse (works on the frozen columns too) */
.dsc-tbl tbody tr:hover td{background-image:linear-gradient(rgba(22,139,145,.14),rgba(22,139,145,.14))}
.dsc-tbl tr.tot td{font-weight:800;background-color:var(--dsc-head);border-top:2px solid #168b91}
</style>
"""


# ---- Site dehired / rehired status --------------------------------------
def _load_site_status():
    """{site: {"current": "dehired"|"rehired", "dehired": "YYYY-MM-DD", "rehired": "YYYY-MM-DD"}}"""
    if not SITE_STATUS_FILE.exists():
        return {}
    try:
        return json.loads(SITE_STATUS_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        st.warning(f"Could not read {SITE_STATUS_FILE.name}: {e}")
        return {}


def _site_status_text(info):
    """'Dehired on 12-Dec-2026' / 'Rehired on ...' / '' for a site with nothing saved."""
    current = (info or {}).get("current")
    if not current or not info.get(current):
        return ""
    return f"{current.title()} on {date.fromisoformat(info[current]):%d-%b-%Y}"


def _site_status_form(site):
    status = _load_site_status()
    info = status.get(site, {})
    saved = lambda k: date.fromisoformat(info[k]) if info.get(k) else date.today()

    left, right = st.columns(2)
    with left:
        choice = st.radio("Status", ["When dehired", "When rehired"],
                          index=1 if info.get("current") == "rehired" else 0, key=f"ss_choice_{site}")
    is_dehired = choice == "When dehired"
    with right:
        dehired_on = st.date_input("Dehired date", saved("dehired"), format="DD/MM/YYYY",
                                   disabled=not is_dehired, key=f"ss_de_{site}")
        rehired_on = st.date_input("Rehired date", saved("rehired"), format="DD/MM/YYYY",
                                   disabled=is_dehired, key=f"ss_re_{site}")

    b1, b2 = st.columns(2)
    save = b1.button("💾 Save", type="primary", use_container_width=True, key=f"ss_save_{site}")
    clear = b2.button("Clear status", disabled=not info, use_container_width=True, key=f"ss_clear_{site}")
    if not (save or clear):
        return
    if clear:
        status.pop(site, None)
    elif is_dehired:
        status[site] = {"current": "dehired", "dehired": dehired_on.isoformat()}
    else:
        if info.get("dehired") and rehired_on < date.fromisoformat(info["dehired"]):
            st.error("Rehired date cannot be before the dehired date.")
            return
        status[site] = {**info, "current": "rehired", "rehired": rehired_on.isoformat()}
    try:
        SITE_STATUS_FILE.write_text(json.dumps(status, indent=2), encoding="utf-8")
    except OSError as e:
        st.error(f"Could not save: {e}")
        return
    st.rerun()                      # closes the pop-up and refreshes the table


# st.dialog needs Streamlit 1.34 or newer (older name: experimental_dialog)
_dialog = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
_site_status_dialog = _dialog("Site status")(lambda site: (st.markdown(f"## {site}"), _site_status_form(site))) if _dialog else None

# Draws the table and sends a clicked site name back to Python WITHOUT reloading the page
_SITE_TABLE_JS = """
export default function({ data, parentElement, setTriggerValue }) {
    let box = parentElement.querySelector('.ss-host');
    if (!box) {
        box = document.createElement('div');
        box.className = 'ss-host';
        parentElement.appendChild(box);
    }
    box.innerHTML = data;
    box.onclick = (e) => {
        const a = e.target.closest('a[data-site]');
        if (a) { e.preventDefault(); setTriggerValue('site', a.dataset.site); }
    };
}
"""


def _show_site_table(table_html, key="ss_matrix"):
    """Show the matcher table; clicking a site name opens the dehired / rehired pop-up."""
    if not (hasattr(st.components, "v2") and _site_status_dialog):
        st.markdown(table_html, unsafe_allow_html=True)
        st.warning("Site pop-up needs a newer Streamlit:  pip install -U streamlit")
        return
    table = st.components.v2.component("site_matrix", js=_SITE_TABLE_JS, isolate_styles=False)
    result = table(data=table_html, key=key, on_site_change=lambda: None)
    if result.site:
        _site_status_dialog(result.site)


# ---- Hide / unhide sites (matcher table) --------------------------------
def _load_hidden_sites():
    """List of site names hidden from the matcher table (saved in hidden_sites.json)."""
    if not HIDDEN_SITES_FILE.exists():
        return []
    try:
        data = json.loads(HIDDEN_SITES_FILE.read_text(encoding="utf-8"))
        return [str(x) for x in data] if isinstance(data, list) else []
    except (OSError, ValueError) as e:
        st.warning(f"Could not read {HIDDEN_SITES_FILE.name}: {e}")
        return []


def _save_hidden_sites(sites):
    try:
        HIDDEN_SITES_FILE.write_text(json.dumps(sorted(sites), indent=2), encoding="utf-8")
        return True
    except OSError as e:
        st.error(f"Could not save: {e}")
        return False


def _hide_sites_form(all_sites):
    """Body of the pop-up: the box holds the hidden sites. Add a site = hide it, remove a site = unhide it."""
    hidden_now = [s_ for s_ in _load_hidden_sites() if s_ in all_sites]
    picked = st.multiselect("Sites hidden from the table", all_sites, default=hidden_now,
                            placeholder="Select the sites to hide ...")
    st.caption("Sites in the box are hidden. Remove a site from the box and press the button to unhide it.")
    b1, b2 = st.columns(2)
    hide = b1.button("🙈 Hide selected", type="primary", use_container_width=True)
    unhide_all = b2.button("👁️ Unhide all", disabled=not hidden_now, use_container_width=True)
    if not (hide or unhide_all):
        return
    # keep any saved name that is not in today's list, so a site that is quiet this month is not forgotten
    keep_other = [s_ for s_ in _load_hidden_sites() if s_ not in all_sites]
    if _save_hidden_sites(keep_other if unhide_all else keep_other + picked):
        st.rerun()                  # closes the pop-up and refreshes the table


_hide_sites_dialog = _dialog("Hide / unhide sites")(_hide_sites_form) if _dialog else None


def _site_machine_matrix(combo_month, rows, months, run_label, unit, dec, col_order,
                         period_label="Selected period", for_screen=True, targets=None, site_status=None):
    """Excel-report style table: one row per Site + Machine, then for every month the columns in
    `col_order` (Total HMR / Total Diesel / Avg), a block for the whole period and a month-on-month Trend.

    Returns (html_text, flat_dataframe_for_csv). With for_screen=False only the CSV frame is built.

    combo_month : one row per UID per month (UID, Month Start, Run, Diesel_Ltr)
    rows        : one row per UID, already filtered and sorted (Site, Machine, UID)
    months      : list of month-start Timestamps (left to right)
    Every Avg = total diesel / total run of that cell - never an average of averages.
    targets     : {UID: (lowest, highest)} target diesel average per machine (None = no Target column, no shading)
    SCREEN: a month with run but no diesel shows '-' (not 0.00, which would look like a super-efficient machine);
            an Avg cell is shaded against that machine's TARGET: green = below the target range,
            amber = inside it, red = above it (more diesel per hour than the target allows).
    CSV   : keeps the plain numbers exactly as before."""
    import pandas as pd

    def num(x):
        return None if x is None or pd.isna(x) else float(x)

    lookup = {(u, pd.Timestamp(m)): (rn, lt)
              for u, m, rn, lt in zip(combo_month["UID"], combo_month["Month Start"],
                                      combo_month["Run"], combo_month["Diesel_Ltr"])}
    heads = {"run": run_label, "ltr": "Total Diesel", "avg": f"Avg ({unit})"}
    months = [pd.Timestamp(m) for m in months]
    groups = [(m.strftime("%b-%Y"), m) for m in months] + [(period_label, None)]
    show_trend = len(months) >= 2

    def cols_for(m):
        """Month blocks get every column; the period block (m is None) gets no Avg - a combined average of
        several months mixes light and heavy months, so it is left out. Totals (HMR, diesel) are kept."""
        return [k for k in col_order if not (m is None and k == "avg")]

    def csv_cell(kind, run, ltr):                       # plain numbers for the CSV
        run, ltr = num(run), num(ltr)
        if run is None:
            return ""
        ltr = 0.0 if ltr is None else ltr
        if run == 0 and ltr == 0:
            return ""
        if kind == "run":
            return f"{run:.1f}"
        if kind == "ltr":
            return f"{ltr:.0f}"
        return f"{ltr / run:.{dec}f}" if run > 0 else ""

    def view_cell(kind, run, ltr, tgt=None, is_period=False):     # -> (text, css classes)
        run, ltr = num(run), num(ltr)
        if run is None:
            return "", ""
        ltr = 0.0 if ltr is None else ltr
        if run == 0 and ltr == 0:
            return "", ""
        if kind == "run":
            return f"{run:,.1f}", ""
        if kind == "ltr":
            return (f"{ltr:,.0f}", "") if ltr > 0 else ("–", "nil")
        if run > 0 and ltr > 0:
            avg, cls = ltr / run, ""
            if not is_period and tgt:                       # colour against the machine's own target range
                a = round(avg, 2)
                cls = "lo" if a < tgt[0] else "mid" if a <= tgt[1] else "hi"
            return f"{avg:.{dec}f}", cls
        return "–", "nil"

    def avg_of(run, ltr):
        run, ltr = num(run), num(ltr)
        return ltr / run if run and run > 0 and ltr and ltr > 0 else None

    def trend_of(a_last, a_prev):                       # -> (text, css class, number or None)
        if a_last is None or a_prev is None:
            return "–", "nil", None
        pct = (a_last / a_prev - 1) * 100
        if pct > 10:
            return f"▲ {pct:+.1f}%", "up", pct
        if pct < -10:
            return f"▼ {pct:+.1f}%", "down", pct
        return f"➖ {pct:+.1f}%", "flat", pct

    # ---- header (two rows, like the Excel sheet) ----
    h1 = ['<tr class="r1"><th class="c1" rowspan="2">Site</th><th class="c2" rowspan="2">Machine</th>'
          + ('<th class="tg" rowspan="2">Monthly Avg<br>Target</th>' if targets is not None else '')]
    h2 = ['<tr class="r2">']
    for gi, (label, m) in enumerate(groups):
        gcls = "pd" if m is None else ("m1" if gi % 2 else "")
        h1.append(f'<th class="g {gcls}" colspan="{len(cols_for(m))}">{html.escape(label)}</th>')
        for i, kind in enumerate(cols_for(m)):
            h2.append(f'<th class="{"g " if i == 0 else ""}{gcls}">{html.escape(heads[kind])}</th>')
    if show_trend:
        h1.append('<th class="g" rowspan="2">Trend<br><span style="font-weight:500;font-size:11px;opacity:.75">'
                  'last vs previous month</span></th>')
    h1.append("</tr>")
    h2.append("</tr>")

    # ---- body ----
    body, flat = [], []
    prev_site = None
    tot_run = {g[0]: [0.0, 0.0] for g in groups}          # totals for the TOTAL row
    for r in rows.itertuples(index=False):
        first = r.Site != prev_site
        prev_site = r.Site
        vals = {}
        for label, m in groups:
            if m is None:        # period block = sum of exactly the months shown / exported
                got = [lookup[(r.UID, mm)] for mm in months if (r.UID, mm) in lookup]
                run = sum(float(a) for a, _ in got if not pd.isna(a)) if got else None
                ltr = sum(float(b) for _, b in got if not pd.isna(b)) if got else None
            else:
                run, ltr = lookup.get((r.UID, m), (None, None))
            vals[label] = (run, ltr)
            if num(run) is not None:
                tot_run[label][0] += float(run)
                tot_run[label][1] += 0.0 if num(ltr) is None else float(ltr)
        tgt = targets.get(r.UID) if targets else None     # this machine's target range, if it has one
        frow = {"Site": r.Site, "Machine": r.Machine}
        tds = []
        if for_screen:
            info = (site_status or {}).get(r.Site)
            note = _site_status_text(info) if first else ""
            note = f'<span class="st {info["current"]}">{html.escape(note)}</span>' if note else ""
            tds = [f'<td class="c1{"" if first else " rep"}" title="{html.escape(str(r.Site))}"><a href="#" data-site="{html.escape(str(r.Site))}">{html.escape(str(r.Site))}</a>{note}</td>',
                   f'<td class="c2" title="{html.escape(str(r.UID))}">{html.escape(str(r.Machine))}</td>']
            if targets is not None:
                tds.append(f'<td class="tg">{_target_label(*tgt)}</td>' if tgt else '<td class="tg nil">–</td>')
        for label, m in groups:
            run, ltr = vals[label]
            for i, kind in enumerate(cols_for(m)):
                frow[f"{label} | {heads[kind]}"] = csv_cell(kind, run, ltr)
                if for_screen:
                    txt, tint = view_cell(kind, run, ltr, tgt, is_period=(m is None))
                    cls = " ".join(c for c in ["g" if i == 0 else "", "avg" if kind == "avg" else "",
                                               "pd" if m is None else "", tint] if c)
                    tds.append(f'<td class="{cls}">{txt}</td>')
        if show_trend:
            ttxt, tcls, tnum = trend_of(avg_of(*vals[groups[len(months) - 1][0]]),
                                        avg_of(*vals[groups[len(months) - 2][0]]))
            frow["Trend % (last vs previous month)"] = "" if tnum is None else f"{tnum:.1f}"
            if for_screen:
                tds.append(f'<td class="g {tcls}">{ttxt}</td>')
        if for_screen:
            body.append(f'<tr class="{"sf" if first else ""}">' + "".join(tds) + "</tr>")
        flat.append(frow)

    if not for_screen:
        return "", pd.DataFrame(flat)

    # ---- total row (weighted: total diesel / total run of the rows shown) ----
    tot = ['<tr class="tot"><td class="c1">TOTAL</td><td class="c2">rows shown</td>'
           + ('<td class="tg"></td>' if targets is not None else '')]
    for label, m in groups:
        run, ltr = tot_run[label]
        for i, kind in enumerate(cols_for(m)):
            txt, _tint = view_cell(kind, run, ltr, is_period=True)
            tot.append(f'<td class="{"g" if i == 0 else ""}">{txt}</td>')
    if show_trend:
        ttxt, tcls, _n = trend_of(avg_of(*tot_run[groups[len(months) - 1][0]]),
                                  avg_of(*tot_run[groups[len(months) - 2][0]]))
        tot.append(f'<td class="g {tcls}">{ttxt}</td>')
    tot.append("</tr>")

    table = ('<div class="dsc-wrap"><table class="dsc-tbl"><thead>' + "".join(h1) + "".join(h2)
             + "</thead><tbody>" + "".join(body) + "".join(tot) + "</tbody></table></div>")
    return _MATRIX_CSS + table, pd.DataFrame(flat)


def _site_machine_excel(combo_month, rows, months, run_label, highlight_above=None, targets=None,
                        site_status=None):
    """The Site + Machine report as an Excel file in the same layout as the manual sheet:
    row 1 = Site | Machine | [Monthly Average Target] | one merged month name over three columns,
    row 2 = Total HMR | Total Diesel | Avg.   Numbers are real numbers (not text).
    targets         : {UID: (lowest, highest)}. When given, a 'Monthly Average Target' column is added and every
                      Avg cell is coloured like Excel's own styles: Good (green) = below the target range,
                      Neutral (amber) = inside it, Bad (red) = above it.
    highlight_above : only used when there are no targets - Avg above this value gets the red 'Bad' look as a
                      live conditional-format rule.
    Returns the .xlsx file as bytes."""
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    months = [pd.Timestamp(m) for m in months]
    lookup = {(u, pd.Timestamp(m)): (rn, lt)
              for u, m, rn, lt in zip(combo_month["UID"], combo_month["Month Start"],
                                      combo_month["Run"], combo_month["Diesel_Ltr"])}
    one_year = len({m.year for m in months}) <= 1
    label = lambda m: m.strftime("%b" if one_year else "%b-%y")
    has_target = targets is not None
    status_col = 4 if has_target else 3                      # Dehired On, then Rehired On
    first_col = status_col + 2                               # first month block starts here

    wb = Workbook()
    ws = wb.active
    if months:
        title = (f"{label(months[0])}-{label(months[-1])} Report" if one_year
                 else f"{label(months[0])} to {label(months[-1])}")
    else:
        title = "Report"
    ws.title = title[:31]

    thin = Side(style="thin", color="000000")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    light = Side(style="thin", color="BFBFBF")
    cell_box = Border(left=light, right=light, top=light, bottom=light)
    head_fill = PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")
    center = Alignment(horizontal="center", vertical="center")
    bold = Font(name="Calibri", size=11, bold=True)
    good = (PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"), Font(name="Calibri", size=11, color="006100"))
    neutral = (PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"), Font(name="Calibri", size=11, color="9C5700"))
    bad = (PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"), Font(name="Calibri", size=11, color="9C0006"))

    # ---- header: two rows ----
    fixed = [(1, "Site"), (2, "Machine")] + ([(3, "Monthly Average Target")] if has_target else [])
    fixed += [(status_col, "Dehired On"), (status_col + 1, "Rehired On")]
    for col, text in fixed:
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        c = ws.cell(row=1, column=col, value=text)
        c.font, c.alignment = bold, Alignment(horizontal="center", vertical="center", wrap_text=True)
    for k, m in enumerate(months):
        c0 = first_col + 3 * k
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + 2)
        ws.cell(row=1, column=c0, value=label(m)).font = bold
        for off, text in enumerate((run_label, "Total Diesel", "Avg")):
            ws.cell(row=2, column=c0 + off, value=text).font = bold
    last_col = first_col - 1 + 3 * len(months)
    for r in (1, 2):
        for col in range(1, last_col + 1):
            c = ws.cell(row=r, column=col)
            c.border, c.fill = box, head_fill
            if c.alignment is None or not c.alignment.wrap_text:
                c.alignment = center

    # ---- body: one row per site + machine, blank where the machine has nothing that month ----
    r = 3
    for row in rows.itertuples(index=False):
        ws.cell(row=r, column=1, value=str(row.Site))
        ws.cell(row=r, column=2, value=str(row.Machine))
        tgt = targets.get(row.UID) if has_target else None
        if has_target:
            tc = ws.cell(row=r, column=3, value=_target_label(*tgt) if tgt else None)
            tc.alignment = center
        info = (site_status or {}).get(row.Site, {})
        for off, key in enumerate(("dehired", "rehired")):
            if info.get(key):
                c = ws.cell(row=r, column=status_col + off, value=date.fromisoformat(info[key]))
                c.number_format, c.alignment = "dd-mmm-yyyy", center
                c.font = Font(name="Calibri", size=11, color="9C0006" if key == "dehired" else "006100")
        for k, m in enumerate(months):
            c0 = first_col + 3 * k
            run, ltr = lookup.get((row.UID, m), (None, None))
            run = None if run is None or pd.isna(run) else float(run)
            ltr = 0.0 if ltr is None or pd.isna(ltr) else float(ltr)
            if run is None or (run == 0 and ltr == 0):
                continue
            ws.cell(row=r, column=c0, value=round(run, 2)).number_format = "#,##0.0"
            ws.cell(row=r, column=c0 + 1, value=round(ltr, 2)).number_format = "#,##0"
            if run > 0:
                avg = round(ltr / run, 2)
                ac = ws.cell(row=r, column=c0 + 2, value=avg)
                ac.number_format = "0.00"
                if tgt and ltr > 0:                          # no diesel issued = nothing to judge, so no colour
                    ac.fill, ac.font = good if avg < tgt[0] else neutral if avg <= tgt[1] else bad
        for col in range(1, last_col + 1):
            ws.cell(row=r, column=col).border = cell_box
        r += 1
    last_row = r - 1

    # ---- no target file: the old simple rule (a real Excel rule, so it updates if the numbers are edited) ----
    if not has_target and highlight_above is not None and last_row >= 3:
        red = CellIsRule(operator="greaterThan", formula=[str(highlight_above)],
                         fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
                         font=Font(color="9C0006"))
        for k in range(len(months)):
            col = get_column_letter(first_col + 2 + 3 * k)
            ws.conditional_formatting.add(f"{col}3:{col}{last_row}", red)

    # ---- comfort: frozen headers and the first columns, column widths, filter ----
    ws.freeze_panes = f"{get_column_letter(first_col)}3"
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 30
    if has_target:
        ws.column_dimensions["C"].width = 16
    for col in range(status_col, last_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13
    if last_row >= 3:
        ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last_row}"

    ws.page_setup.orientation = "landscape"            # prints on one page wide
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------
# ANALYSIS 4 - DIESEL AVERAGE: SITE + MACHINE COMBINATION ANALYSIS
# ------------------------------------------------------------

def render_diesel_comparison(conn_str: str):
    """Compare monthly diesel efficiency by site, machine and exact site-machine UID.

    Source views are the same monthly HMR/KMR views used by Diesel Average.
    Averages are weighted (total diesel / total run), never averages of averages.
    """
    import numpy as np
    import pandas as pd

    st.markdown('<div class="section-heading">🏗️ Diesel Performance – Site & Machine Combination</div>',
                unsafe_allow_html=True)
    st.caption(
        "Six-month comparison to identify which machine performs best at which site. "
        "Lower LPH / L/km means better diesel-issued efficiency. HMR and KMR machines are analysed separately."
    )

    mode = st.radio(
        "Measurement", ["HMR · Litres per hour", "KMR · Litres per km"],
        horizontal=True, key="dsc_mode", label_visibility="collapsed"
    )
    is_hmr = mode.startswith("HMR")
    view_name = "dbo.vw_diesel_hmr_monthly" if is_hmr else "dbo.vw_diesel_km_monthly"
    run_col = "Total HMR" if is_hmr else "Total KM"
    unit = "LPH" if is_hmr else "L/km"
    decimals = 2 if is_hmr else 3

    df = _load(conn_str, view_name, "[Month Start], UID", "analysis_05_performance_meter.sql")
    if df is None:
        return
    required = {"UID", "Month Start", run_col, "Diesel Issued Ltr"}
    missing = required - set(df.columns)
    if missing:
        st.error("The SQL view is missing required columns: " + ", ".join(sorted(missing)))
        return

    df = df.copy()
    df["Month Start"] = pd.to_datetime(df["Month Start"], errors="coerce")
    df = _to_numbers(df, [run_col, "Diesel Issued Ltr"])
    df = df.dropna(subset=["Month Start"])
    if is_hmr:
        # nothing is removed on this tab: rows above 24 hours/day are only listed so the entry can be checked
        kept, flagged = _drop_impossible_hours(df, run_col)
        if flagged:
            bad = df.loc[~df.index.isin(kept.index), ["UID", "Month Start", run_col]]
            names = ", ".join(f"{u} ({m:%b-%Y}: {h:,.0f} hrs)" for u, m, h in bad.itertuples(index=False))
            st.warning(f"Included, but please check: {flagged} machine-month row(s) show more than 24 hours/day: {names}")

    # UID convention used elsewhere in this dashboard: SITE-MACHINE.
    # Preserve the complete UID as the combination key; only split the first hyphen.
    df["UID"] = df["UID"].astype(str).str.strip()
    df["Site"] = df["UID"].str.split("-", n=1).str[0].str.strip()
    df["Machine"] = df["UID"].str.split("-", n=1).str[1].fillna(df["UID"]).str.strip()
    df = df[(df["Site"] != "") & (df["Machine"] != "")]
    df["Month"] = df["Month Start"].dt.strftime("%b-%Y")
    month_starts = sorted(df["Month Start"].dropna().unique())
    month_labels = [pd.Timestamp(m).strftime("%b-%Y") for m in month_starts]

    f1, f2, f3, f4 = st.columns([2.6, 2, 1.5, 1])
    with f1:
        picked = st.multiselect("Months", month_labels, default=month_labels[-6:], key="dsc_months")
    with f2:
        sites = sorted(df["Site"].dropna().unique().tolist())
        site_filter = st.multiselect("Sites", sites, key="dsc_sites", placeholder="All sites")
    with f3:
        min_run = st.number_input("Minimum run to rank", min_value=0.0,
                                  value=float(MIN_HMR_TO_RANK if is_hmr else MIN_KM_TO_RANK),
                                  step=10.0 if is_hmr else 50.0, key="dsc_min_run")
    with f4:
        st.write("")
        if st.button("↻ Reload", key="dsc_reload", use_container_width=True):
            load_view.clear()
            st.rerun()

    if not picked:
        st.info("Select at least one month to compare performance.")
        return
    v = df[df["Month"].isin(picked)].copy()
    if site_filter:
        v = v[v["Site"].isin(site_filter)]
    v[run_col] = pd.to_numeric(v[run_col], errors="coerce").fillna(0)
    v["Diesel Issued Ltr"] = pd.to_numeric(v["Diesel Issued Ltr"], errors="coerce").fillna(0)

    # Monthly aggregation helper: calculate weighted efficiency after summing litres and run.
    def aggregate(keys):
        g = (v.groupby(keys + ["Month Start"], as_index=False)
             .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum")))
        g[unit] = (g["Diesel_Ltr"] / g["Run"]).where(g["Run"] > 0)
        return g

    # 1) All sites, one row per site, monthly efficiency columns.
    site_month = aggregate(["Site"])
    site_total = (v.groupby("Site", as_index=False)
                  .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum")))
    site_total[unit] = (site_total["Diesel_Ltr"] / site_total["Run"]).where(site_total["Run"] > 0)
    site_wide = site_month.pivot(index="Site", columns="Month Start", values=unit)
    site_wide = site_wide.reindex(columns=month_starts)
    site_wide.columns = [pd.Timestamp(c).strftime("%b-%Y") for c in site_wide.columns]
    site_table = site_total.merge(site_wide, left_on="Site", right_index=True, how="left")
    site_table = site_table.sort_values(unit, ascending=True, na_position="last")

    # 2) Machine identity (UID suffix) across sites, monthly weighted efficiency.
    machine_month = aggregate(["Machine"])
    machine_total = (v.groupby("Machine", as_index=False)
                     .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum")))
    machine_total[unit] = (machine_total["Diesel_Ltr"] / machine_total["Run"]).where(machine_total["Run"] > 0)
    machine_wide = machine_month.pivot(index="Machine", columns="Month Start", values=unit)
    machine_wide = machine_wide.reindex(columns=month_starts)
    machine_wide.columns = [pd.Timestamp(c).strftime("%b-%Y") for c in machine_wide.columns]
    machine_table = machine_total.merge(machine_wide, left_on="Machine", right_index=True, how="left")
    machine_table = machine_table[machine_table["Run"] >= min_run].sort_values(unit, ascending=True, na_position="last")

    # 3) Exact site + machine combination. UID is retained as the unique pairing.
    combo_month = aggregate(["Site", "Machine", "UID"])
    combo_total = (v.groupby(["Site", "Machine", "UID"], as_index=False)
                   .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum")))
    combo_total[unit] = (combo_total["Diesel_Ltr"] / combo_total["Run"]).where(combo_total["Run"] > 0)
    combo_wide = combo_month.pivot(index="UID", columns="Month Start", values=unit)
    combo_wide = combo_wide.reindex(columns=month_starts)
    combo_wide.columns = [pd.Timestamp(c).strftime("%b-%Y") for c in combo_wide.columns]
    combo_table = combo_total.merge(combo_wide, left_on="UID", right_index=True, how="left")
    combo_table = combo_table[combo_table["Run"] >= min_run].copy()
    combo_table = combo_table.sort_values(unit, ascending=True, na_position="last").reset_index(drop=True)
    combo_table.insert(0, "Rank", range(1, len(combo_table) + 1))

    fleet_run = v[run_col].sum()
    fleet_ltr = v["Diesel Issued Ltr"].sum()
    fleet_avg = fleet_ltr / fleet_run if fleet_run > 0 else np.nan
    best_combo = combo_table.iloc[0] if not combo_table.empty else None
    worst_combo = combo_table.iloc[-1] if not combo_table.empty else None

    k = st.columns(4)
    k[0].metric("Fleet weighted average", f"{fleet_avg:.{decimals}f} {unit}" if pd.notna(fleet_avg) else "—")
    k[1].metric("Sites analysed", f"{site_table['Site'].nunique():,}")
    k[2].metric("Machine types", f"{machine_table['Machine'].nunique():,}")
    k[3].metric("Site-machine combinations", f"{len(combo_table):,}")

    if best_combo is not None:
        st.success(f"Best recorded combination: **{best_combo['Site']} · {best_combo['Machine']}** — "
                   f"{best_combo[unit]:.{decimals}f} {unit} across the selected period.")
        if worst_combo is not None and len(combo_table) > 1:
            st.caption(f"Highest {unit}: {worst_combo['Site']} · {worst_combo['Machine']} "
                       f"({worst_combo[unit]:.{decimals}f} {unit}).")

    # ------------------------------------------------------------------
    # 1. SITE + MACHINE COMBINATION MATCHER  (same layout as the Excel performance report)
    #    one row per site + machine, then for the latest months: Total HMR | Total Diesel | Avg
    # ------------------------------------------------------------------
    run_short = "HMR" if is_hmr else "KM"
    picked_starts = [m for m in month_starts if pd.Timestamp(m).strftime("%b-%Y") in picked]
    show_starts = picked_starts[-MATRIX_MONTHS_ON_SCREEN:]          # the page shows only the latest few months
    show_set = {pd.Timestamp(m) for m in show_starts}

    # the CSV is built from the FULL data: every month, every site-machine, no screen filters
    all_df = df.copy()
    all_df[run_col] = all_df[run_col].fillna(0)
    all_df["Diesel Issued Ltr"] = all_df["Diesel Issued Ltr"].fillna(0)
    all_month = (all_df.groupby(["Site", "Machine", "UID", "Month Start"], as_index=False)
                 .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum")))
    all_rows = (all_df.groupby(["Site", "Machine", "UID"], as_index=False)
                .agg(Run=(run_col, "sum"), Diesel_Ltr=("Diesel Issued Ltr", "sum"))
                .sort_values(["Site", "Machine"], key=lambda s_: s_.str.lower()).reset_index(drop=True))
    all_starts = sorted(all_df["Month Start"].dropna().unique())
    tgt = _load_targets() if is_hmr else None                 # machine-wise TARGET diesel avg (Avg_Dsl.xlsx)
    tgt_ok = bool(tgt and tgt["ok"] and tgt["n"] > 0)
    all_rows_t = _attach_targets(all_rows, tgt) if tgt_ok else all_rows
    excel_all = _site_machine_excel(all_month, all_rows_t, all_starts, run_col,
                                    highlight_above=None if tgt_ok else (EXCEL_AVG_HIGHLIGHT if is_hmr else None),
                                    targets=_target_map(all_rows_t) if tgt_ok else None,
                                    site_status=_load_site_status())

    st.markdown("### 1. Site + Machine combination matcher")
    st.caption(f"One row per site + machine, with Total {run_short}, Total Diesel and Avg ({unit}) for each of the "
               f"latest {MATRIX_MONTHS_ON_SCREEN} months. Avg = that month's total diesel ÷ total run.")

    top = st.columns([2.2, 2.4, 2.2, 2.6])
    with top[0]:
        comparison = st.selectbox("View", ["All combinations", "Same machine across sites",
                                           "Different machines at one site"], key="dsc_compare_mode")
    with top[1]:
        search = st.text_input("Search", placeholder="Type a site or machine name ...", key="dsc_search")
    with top[2]:
        row_sort = st.selectbox("Sort rows", ["Site, then machine (as in Excel)", "Lowest average first",
                                              "Highest average first"], key="dsc_row_sort")
    with top[3]:
        st.write("")
        _first = pd.Timestamp(all_starts[0]) if all_starts else pd.Timestamp.today()
        _last = pd.Timestamp(all_starts[-1]) if all_starts else _first
        st.download_button(f"⬇️ Download ALL data (Excel · {len(all_starts)} months)",
                           excel_all,
                           file_name=f"Site_Machine_Report_{_first:%b%Y}_to_{_last:%b%Y}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="dsc_matrix_dl", use_container_width=True,
                           help=f"Every month in the data and every site-machine ({len(all_rows)} rows) in the same "
                                "layout as the Excel performance report, whatever is filtered on screen.")

    shown = combo_table.copy()
    if comparison == "Same machine across sites":            # the extra choice appears only when it is needed
        machine_names = sorted(shown["Machine"].unique().tolist())
        if machine_names:
            selected_machine = st.selectbox("Which machine?", machine_names, key="dsc_same_machine")
            shown = shown[shown["Machine"] == selected_machine]
    elif comparison == "Different machines at one site":
        site_names = sorted(shown["Site"].unique().tolist())
        if site_names:
            focus_site = st.selectbox("Which site?", site_names, key="dsc_focus_site")
            shown = shown[shown["Site"] == focus_site]
    if search.strip():
        q = search.strip().lower()
        shown = shown[shown["Site"].str.lower().str.contains(q, regex=False)
                      | shown["Machine"].str.lower().str.contains(q, regex=False)]
    if row_sort == "Lowest average first":
        shown = shown.sort_values(unit, ascending=True, na_position="last")
    elif row_sort == "Highest average first":
        shown = shown.sort_values(unit, ascending=False, na_position="last")
    else:
        shown = shown.sort_values(["Site", "Machine"], key=lambda s_: s_.str.lower())
    # a machine with nothing in the months shown would only be an empty row, so leave it off the screen
    active = combo_month[combo_month["Month Start"].isin(show_set)
                         & ((combo_month["Run"] > 0) | (combo_month["Diesel_Ltr"] > 0))]["UID"].unique()
    shown = shown[shown["UID"].isin(active)]
    hidden_sites = _load_hidden_sites()
    if hidden_sites:                                          # sites hidden with the button under the table
        shown = shown[~shown["Site"].isin(hidden_sites)]
    shown = shown.reset_index(drop=True)
    if tgt_ok:
        shown = _attach_targets(shown, tgt)
    elif is_hmr and tgt is not None:
        st.warning(f"Target file could not be used, so the table is shown without targets: {tgt['error']}")

    if shown.empty:
        st.info("No site-machine combinations match this selection (check the months, the search and the minimum run).")
    else:
        # ---- summary strip: three numbers that answer "what am I looking at?" ----
        per = (combo_month[combo_month["UID"].isin(shown["UID"]) & combo_month["Month Start"].isin(show_set)]
               .groupby("UID", as_index=False).agg(run=("Run", "sum"), ltr=("Diesel_Ltr", "sum")))
        with_diesel = per[(per["run"] > 0) & (per["ltr"] > 0)]
        fleet = with_diesel["ltr"].sum() / with_diesel["run"].sum() if not with_diesel.empty else np.nan
        no_diesel = int((per["ltr"] <= 0).sum())
        kc = st.columns(3)
        with kc[0], st.container(border=True):
            st.metric("Site-machine rows", f"{len(shown)}")
        with kc[1], st.container(border=True):
            st.metric(f"Average of machines with diesel ({unit})",
                      f"{fleet:.{decimals}f}" if pd.notna(fleet) else "—",
                      help="Total diesel / total run of the machines shown that were issued diesel in these months.")
        with kc[2], st.container(border=True):
            st.metric("No diesel issued", f"{no_diesel} machine(s)",
                      help="Machines shown with zero diesel issued in the months displayed. "
                           "Diesel is issued every 3-5 days, so check the previous month before drawing a conclusion.")

        matrix_html, _unused = _site_machine_matrix(
            combo_month, shown, show_starts, run_col, unit, decimals,
            col_order=("run", "ltr", "avg"),           # change this order to re-arrange the 3 columns
            period_label=f"Last {len(show_starts)} month(s)",
            targets=_target_map(shown) if tgt_ok else None,
            site_status=_load_site_status())
        _show_site_table(matrix_html)
        if tgt_ok:
            st.caption("🟩 green = Avg below the machine's target  ·  🟨 amber = inside the target range  ·  "
                       "🟥 red = above the target (more diesel per hour than allowed)  ·  – = no diesel issued that "
                       "month  ·  blank = machine not running / no entry  ·  Trend = latest month vs the month before.")
            missing = shown[shown["tmin"].isna()]
            similar = shown[shown["thow"] == "similar"]
            with st.expander(f"🎯 Targets: {len(shown) - len(missing)} of {len(shown)} machines shown have a target "
                             f"(file: {Path(TARGET_FILE).name}, {tgt['n']} machines read)"):
                st.caption(f"Columns used - {tgt['cols']}.  Rows in the file without a readable target: {tgt['skipped']}.")
                if len(similar):
                    st.write(f"**{len(similar)} matched by similar name - please check they are right:**")
                    st.dataframe(pd.DataFrame({"Dashboard": similar["Site"] + " / " + similar["Machine"],
                                               "Matched to (in Avg_Dsl.xlsx)": similar["tfile"],
                                               "Target": [_target_label(a_, b_) for a_, b_ in zip(similar["tmin"], similar["tmax"])]}),
                                 hide_index=True, use_container_width=True)
                if len(missing):
                    st.write(f"**{len(missing)} machine(s) with no target found:**")
                    st.dataframe(pd.DataFrame({"Site": missing["Site"], "Machine": missing["Machine"],
                                               "UID (copy this)": missing["UID"],
                                               "Closest in the file": missing["tguess"]}),
                                 hide_index=True, use_container_width=True)
                    st.caption("To fix one: in Avg_Dsl.xlsx add a column headed UID and paste the UID above on that "
                               "machine's row (or correct the spelling of Site / Machine). Save the file - the dashboard "
                               "picks the change up on the next refresh.")
                elif not len(similar):
                    st.write("Every machine shown has a target.")
        else:
            st.caption("Trend = latest month vs the month before  ·  – = no diesel issued that month  ·  "
                       "blank = machine not running / no entry.")

    # ---- Hide / unhide sites: button -> pop-up with all site names ----
    all_site_names = sorted(all_rows["Site"].dropna().astype(str).unique().tolist(), key=str.lower)
    n_hidden = len([s_ for s_ in _load_hidden_sites() if s_ in all_site_names])
    if _hide_sites_dialog is None:
        st.warning("The hide / unhide pop-up needs a newer Streamlit:  pip install -U streamlit")
    elif st.button(f"🙈 Hide / unhide sites ({n_hidden} hidden)" if n_hidden else "🙈 Hide / unhide sites",
                   key="dsc_hide_sites_btn"):
        _hide_sites_dialog(all_site_names)

    # ---- O&M sites: button -> the same matcher table, only for sites listed in the PO register ----
    show_om = st.session_state.get("dsc_show_om", False)
    if st.button("✖ Close O&M sites" if show_om else "🛠️ Show O&M sites", key="dsc_om_btn"):
        st.session_state["dsc_show_om"] = not show_om
        st.rerun()
    if show_om:
        st.markdown("#### O&M sites – Site + Machine combination")
        om_names, problem = _om_sites()
        if problem:
            st.warning(problem)
        else:
            om_keys = {_norm_key(n) for n in om_names}
            # built from combo_table, so hidden sites and the "View" box do not remove O&M rows
            om = combo_table[combo_table["Site"].map(_norm_key).isin(om_keys)
                             & combo_table["UID"].isin(active)]
            if search.strip():
                q = search.strip().lower()
                om = om[om["Site"].str.lower().str.contains(q, regex=False)
                        | om["Machine"].str.lower().str.contains(q, regex=False)]
            if row_sort == "Lowest average first":
                om = om.sort_values(unit, ascending=True, na_position="last")
            elif row_sort == "Highest average first":
                om = om.sort_values(unit, ascending=False, na_position="last")
            else:
                om = om.sort_values(["Site", "Machine"], key=lambda s_: s_.str.lower())
            om = om.reset_index(drop=True)
            if tgt_ok:
                om = _attach_targets(om, tgt)

            if om.empty:
                st.info("No O&M machines match the current months, sites, search and minimum run.")
            else:
                om_html, _unused = _site_machine_matrix(
                    combo_month, om, show_starts, run_col, unit, decimals,
                    col_order=("run", "ltr", "avg"),
                    period_label=f"Last {len(show_starts)} month(s)",
                    targets=_target_map(om) if tgt_ok else None,
                    site_status=_load_site_status())
                _show_site_table(om_html, key="ss_matrix_om")

                om_rows = all_rows_t[all_rows_t["Site"].map(_norm_key).isin(om_keys)].reset_index(drop=True)
                om_excel = _site_machine_excel(
                    all_month[all_month["UID"].isin(om_rows["UID"])], om_rows, all_starts, run_col,
                    highlight_above=None if tgt_ok else (EXCEL_AVG_HIGHLIGHT if is_hmr else None),
                    targets=_target_map(om_rows) if tgt_ok else None,
                    site_status=_load_site_status())
                st.download_button("⬇️ Download O&M sites (Excel · all months)", om_excel,
                                   file_name="OM_Sites_Report.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   key="dsc_om_dl")

            # names typed in the tab that match nothing in the dashboard (usually a spelling difference)
            known = {_norm_key(n) for n in all_site_names}
            unknown = [n for n in om_names if _norm_key(n) not in known]
            if unknown:
                st.warning(f"Not found in the {run_short} data: {', '.join(unknown)}. "
                           f"Dashboard site names are: {', '.join(all_site_names)}")

    st.markdown("### 2. Site-wise monthly diesel average")
    st.caption("One row per site. Each monthly figure is total diesel issued ÷ total HMR/KM for that site.")
    site_show = site_table.rename(columns={"Run": "Total run", "Diesel_Ltr": "Diesel issued (L)"}).reset_index(drop=True)
    site_cfg = {"Total run": st.column_config.NumberColumn("Total run", format="%,.1f"),
                "Diesel issued (L)": st.column_config.NumberColumn("Diesel issued (L)", format="%,.1f"),
                unit: st.column_config.NumberColumn(unit, format=f"%.{decimals}f")}
    for m in month_labels:
        if m in site_show.columns:
            site_cfg[m] = st.column_config.NumberColumn(m, format=f"%.{decimals}f")
    st.dataframe(site_show, use_container_width=True, hide_index=True, column_config=site_cfg, height=340)
    st.download_button("⬇️ Download site-wise CSV", site_show.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"site_diesel_average_{'hmr' if is_hmr else 'kmr'}.csv",
                       mime="text/csv", key="dsc_site_dl")

    st.markdown("### 3. Machine-wise monthly diesel average")
    st.caption("Same machine name grouped across all selected sites. Use this to compare where a machine type performs better.")
    machine_show = machine_table.rename(columns={"Run": "Total run", "Diesel_Ltr": "Diesel issued (L)"}).reset_index(drop=True)
    machine_cfg = {"Total run": st.column_config.NumberColumn("Total run", format="%,.1f"),
                   "Diesel issued (L)": st.column_config.NumberColumn("Diesel issued (L)", format="%,.1f"),
                   unit: st.column_config.NumberColumn(unit, format=f"%.{decimals}f")}
    for m in month_labels:
        if m in machine_show.columns:
            machine_cfg[m] = st.column_config.NumberColumn(m, format=f"%.{decimals}f")
    st.dataframe(machine_show, use_container_width=True, hide_index=True, column_config=machine_cfg, height=340)
    st.download_button("⬇️ Download machine-wise CSV", machine_show.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"machine_diesel_average_{'hmr' if is_hmr else 'kmr'}.csv",
                       mime="text/csv", key="dsc_machine_dl")

    st.markdown("### 4. Six-month combination trend")
    if not combo_table.empty:
        trend_choices = combo_table["UID"].astype(str).tolist()
        selected_uid = st.selectbox("Select site-machine combination", trend_choices, key="dsc_trend_uid")
        selected = combo_month[combo_month["UID"].astype(str) == selected_uid].copy()
        selected["Month"] = selected["Month Start"].dt.strftime("%b-%Y")
        selected = selected.sort_values("Month Start")
        if not selected.empty:
            import altair as alt
            line = (alt.Chart(selected).mark_line(point=True, strokeWidth=3)
                    .encode(x=alt.X("Month Start:T", title="Month", axis=alt.Axis(format="%b-%y", labelAngle=0)),
                            y=alt.Y(f"{unit}:Q", title=unit, scale=alt.Scale(zero=False)),
                            tooltip=[alt.Tooltip("Month Start:T", title="Month", format="%b %Y"),
                                     alt.Tooltip(f"{unit}:Q", title=unit, format=f".{decimals}f"),
                                     alt.Tooltip("Run:Q", title="Run", format=",.1f"),
                                     alt.Tooltip("Diesel_Ltr:Q", title="Diesel issued (L)", format=",.1f")])
                    .properties(height=280))
            st.altair_chart(line, use_container_width=True)
    else:
        st.info("No combinations meet the minimum run threshold in the selected period.")

    st.caption(
        "Important: this is diesel-issued efficiency, not confirmed tank-to-engine fuel consumption. "
        "A lower figure is only a fair comparison when machines are comparable and have sufficient run data. "
        "UID site is derived from the text before the first hyphen; please verify UID naming is consistent."
    )


# ------------------------------------------------------------
# ANALYSIS - PERFORMANCE METER (Top 5 / Worst 5)
# ------------------------------------------------------------

def _top_worst(df, sort_cols, best_is_low=True, n=TOP_N):
    """Return (best, worst) tables. Worst is listed worst-first.
    If fewer than 2*n machines exist, each list is cut to half so a machine
    never appears in both Top and Worst."""
    d = df.sort_values(sort_cols + ["UID"], ascending=[best_is_low] * len(sort_cols) + [True])
    d = d.reset_index(drop=True)
    k = min(n, len(d) // 2)
    best = d.head(k).copy()
    worst = d.iloc[::-1].head(k).copy().reset_index(drop=True)
    medals = ["🥇 1", "🥈 2", "🥉 3"] + [str(i) for i in range(4, k + 1)]
    best.insert(0, "Rank", medals[:k])
    worst.insert(0, "Rank", [f"🔴 {i}" for i in range(1, k + 1)])
    return best, worst, k


def _render_top_three_podium(frame, value_col, value_label, number_format="{:.2f}"):
    """Show the first three ranked machines as a visual podium; ranking is unchanged."""
    if frame is None or frame.empty:
        return
    medals = {
        1: ("🥇", "1ST PLACE", "pm-gold"),
        2: ("🥈", "2ND PLACE", "pm-silver"),
        3: ("🥉", "3RD PLACE", "pm-bronze"),
    }
    # Display ranks in reading order: 1st, then 2nd, then 3rd.
    cards = st.columns(3, gap="medium")
    for col, rank in zip(cards, [1, 2, 3]):
        if len(frame) < rank:
            continue
        row = frame.iloc[rank - 1]
        medal, place, css_class = medals[rank]
        machine = html.escape(str(row.get("UID", "—")))
        try:
            value = number_format.format(float(row[value_col]))
        except (TypeError, ValueError):
            value = "—"
        markup = (
            f'<div class="pm-podium {css_class} pm-place-{rank}">'
            f'<div class="pm-podium-medal">{medal}</div>'
            f'<div class="pm-podium-place">{place}</div>'
            f'<div class="pm-podium-name" title="{machine}">{machine}</div>'
            f'<div class="pm-podium-value">{value}</div>'
            f'<div class="pm-podium-label">{html.escape(value_label)}</div></div>'
        )
        with col:
            st.markdown(markup, unsafe_allow_html=True)


def _drop_impossible_hours(df, run_col):
    """Safety net: a machine cannot run more than 24 h a day. A machine-month with more hours than the
    month has (e.g. a whole closing HMR counted as hours) is a data problem, so it is left out.
    Returns (clean_df, number_left_out)."""
    limit = df["Month Start"].dt.days_in_month * MAX_HOURS_PER_DAY
    bad = df[run_col] > limit
    return df[~bad], int(bad.sum())


def _diesel_section(df, in_months, total_col, ratio_col, ratio_label, min_total,
                    title, caption, missing_msg, inverse_col=None, inverse_label=None):
    """Render a polished ranking panel without changing its underlying calculations."""
    st.markdown(f'<div class="pm-section-title">{title}</div>', unsafe_allow_html=True)
    st.caption(caption)
    if df is None:
        st.info(missing_msg)
        return
    if total_col == "Total HMR":
        df, dropped = _drop_impossible_hours(df, total_col)
        if dropped:
            st.caption(f"⚠️ {dropped} machine-month(s) with more hours than the month has were left out "
                       "(an HMR entry problem).")

    g = (in_months(df).groupby("UID", as_index=False)
         .agg(**{total_col: (total_col, "sum"), "Diesel (ltr)": ("Diesel Issued Ltr", "sum")}))
    seen = len(g)
    g = g[(g[total_col] >= min_total) & (g["Diesel (ltr)"] > 0)].copy()
    g[ratio_col] = g["Diesel (ltr)"] / g[total_col]
    if inverse_col:
        g[inverse_col] = g[total_col] / g["Diesel (ltr)"]

    tot = g[total_col].sum()
    fleet = (g["Diesel (ltr)"].sum() / tot) if len(g) and tot else None
    k1, k2, k3 = st.columns(3)
    with k1:
        st.metric("Machines ranked", f"{len(g):,}")
    with k2:
        st.metric(f"Fleet average · {ratio_label}", f"{fleet:.3f}" if fleet is not None else "—")
    with k3:
        st.metric("Excluded machines", f"{seen - len(g):,}")

    if len(g) < 2:
        st.info("Not enough machines with run and diesel in these months to rank.")
        return

    best, worst, k = _top_worst(g, [ratio_col], best_is_low=True)
    cols = ["Rank", "UID", ratio_col] + ([inverse_col] if inverse_col else []) + [total_col, "Diesel (ltr)"]
    cfg = {
        ratio_col: st.column_config.NumberColumn(ratio_label, format="%.3f"),
        total_col: st.column_config.NumberColumn(total_col, format="%.1f"),
        "Diesel (ltr)": st.column_config.NumberColumn("Diesel (ltr)", format="%.1f"),
    }
    if inverse_col:
        cfg[inverse_col] = st.column_config.NumberColumn(inverse_label, format="%.2f")
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown(f'<div class="pm-ranking-heading pm-best">🏆 TOP {k} · MOST EFFICIENT</div>', unsafe_allow_html=True)
        _render_top_three_podium(best, ratio_col, ratio_label,
                                 "{:.3f}" if ratio_col == "Diesel per KM" else "{:.2f}")
        if k > 3:
            st.dataframe(best.iloc[3:][cols], use_container_width=True, hide_index=True, column_config=cfg)
    with c2:
        st.markdown(f'<div class="pm-ranking-heading pm-worst">⚠️ WORST {k} · HIGHEST DIESEL RATE</div>', unsafe_allow_html=True)
        st.dataframe(worst[cols], use_container_width=True, hide_index=True, column_config=cfg)
    if k < TOP_N:
        st.caption(f"Only {len(g)} machines are ranked, so each list shows {k}.")


def _breakdown_meter_section(bd, cov, in_months):
    st.markdown('<div class="pm-section-title">🔧 Breakdown Performance</div>', unsafe_allow_html=True)
    st.caption("Total breakdown hours in the selected months. Fewer hours = better. "
               f"Machines with data on fewer than {MIN_COVERAGE_PCT}% of the days are left out, "
               "because missing entries would make a machine look falsely perfect.")
    if bd is None:
        st.info("Breakdown view not available.")
        return
    b = (in_months(bd).groupby("UID")
         .agg(**{"Breakdown Hours": ("Breakdown Hours", "sum"),
                 "Breakdown Events": ("Breakdown Events", "sum")}))
    if cov is not None:
        c = in_months(cov).groupby("UID").agg(exp=("Expected Days", "sum"), ent=("Entry Days", "sum"))
        c["Coverage %"] = (c["ent"] / c["exp"] * 100).where(c["exp"] > 0)
        t = c[["Coverage %"]].join(b, how="left")
    else:
        t = b.copy()
        t["Coverage %"] = float("nan")
        st.caption("Coverage view not found, so low-data machines could not be filtered out.")
    t[["Breakdown Hours", "Breakdown Events"]] = t[["Breakdown Hours", "Breakdown Events"]].fillna(0)
    t = t.reset_index()
    total_machines = len(t)
    if cov is not None:
        t = t[t["Coverage %"] >= MIN_COVERAGE_PCT]

    k1, k2, k3 = st.columns(3)
    k1.metric("Machines ranked", f"{len(t):,}")
    k2.metric("Zero-breakdown machines", f"{int((t['Breakdown Hours'] == 0).sum()):,}")
    k3.metric("Excluded · low data", f"{total_machines - len(t):,}")
    if len(t) < 2:
        st.info("Not enough machines to rank in these months.")
        return
    best, worst, k = _top_worst(t, ["Breakdown Hours", "Breakdown Events"], best_is_low=True)
    cols = ["Rank", "UID", "Breakdown Hours", "Breakdown Events", "Coverage %"]
    cfg = {
        "Breakdown Hours": st.column_config.NumberColumn("Breakdown Hrs", format="%.2f"),
        "Breakdown Events": st.column_config.NumberColumn("Events", format="%d"),
        "Coverage %": st.column_config.NumberColumn("Data coverage", format="%.0f%%"),
    }
    # Risk factor is a relative indicator: the machine with the highest
    # breakdown hours in this selected period is 100; other machines are
    # scaled against it. Breakdown events are shown as supporting context.
    max_hours = float(t["Breakdown Hours"].max()) if len(t) else 0.0
    risk = worst.copy()
    risk["Risk Factor"] = (
        risk["Breakdown Hours"] / max_hours * 100
        if max_hours > 0 else 0
    )

    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown(f'<div class="pm-ranking-heading pm-best">✅ TOP {k} · LEAST BREAKDOWN</div>', unsafe_allow_html=True)
        st.dataframe(best[cols], use_container_width=True, hide_index=True, column_config=cfg)
    with c2:
        st.markdown(f'<div class="pm-ranking-heading pm-worst">🚨 TOP 5 BREAKDOWN RISK METER · HIGHEST FIRST</div>', unsafe_allow_html=True)
        st.caption("Top five machines by breakdown hours. The highest breakdown hours score 100; other machines are scaled against that maximum.")
        for rank_no, (_, risk_row) in enumerate(risk.head(5).iterrows(), start=1):
            machine = html.escape(str(risk_row.get("UID", "—")))
            hours = float(risk_row.get("Breakdown Hours", 0) or 0)
            events = int(risk_row.get("Breakdown Events", 0) or 0)
            factor = float(risk_row.get("Risk Factor", 0) or 0)
            bar_width = max(0.0, min(100.0, factor))
            card = (
                '<div class="pm-risk-card">'
                '<div class="pm-risk-top">'
                f'<span class="pm-risk-machine">{machine}</span>'
                f'<span class="pm-risk-score">#{rank_no} &nbsp; {factor:.0f}/100</span>'
                '</div>'
                '<div class="pm-risk-track">'
                f'<div class="pm-risk-fill" style="width:{bar_width:.1f}%"></div>'
                '</div>'
                '<div class="pm-risk-meta">'
                f'<span>{hours:.2f} breakdown hours</span>'
                f'<span>{events} events</span>'
                '</div></div>'
            )
            st.markdown(card, unsafe_allow_html=True)
        if k > 5:
            st.dataframe(worst.iloc[5:][cols], use_container_width=True, hide_index=True, column_config=cfg)
    zero = int((t["Breakdown Hours"] == 0).sum())
    if zero > k:
        st.caption(f"{zero} machines have zero breakdown, so the Top list is a tie. Ties are ordered by events, then by name.")


def render_performance_meter(conn_str: str):
    import pandas as pd

    st.markdown('<div class="section-heading">🏁 Performance Meter</div>', unsafe_allow_html=True)
    st.caption(
        f"Top {TOP_N} and Worst {TOP_N} machines, shown in this order: "
        "diesel per running hour (HMR machines), diesel per kilometre (KMR machines), "
        "then total breakdown time. Lower diesel usage and fewer breakdown hours are better. "
        "Pick the months below - rankings cover the selected months together."
    )

    km = _load(conn_str, "dbo.vw_diesel_km_monthly", "[Month Start], UID",
               "analysis_05_performance_meter.sql")
    hmr = _load(conn_str, "dbo.vw_diesel_hmr_monthly", "[Month Start], UID",
                "analysis_05_performance_meter.sql")
    bd = _load(conn_str, "dbo.vw_breakdown_monthly", "[Month Start], UID",
               "analysis_02_breakdown_limit.sql")
    try:    # the coverage view gives the FULL machine list and how complete each machine's data is
        cov = load_view(conn_str, "dbo.vw_coverage_monthly", "[Month Start], UID")
    except Exception:
        cov = None
    if km is None and hmr is None and bd is None:
        return

    if km is not None:
        km = _to_numbers(km, ["Total KM", "Diesel Issued Ltr"])
        km["Month Start"] = pd.to_datetime(km["Month Start"])
    if hmr is not None:
        hmr = _to_numbers(hmr, ["Total HMR", "Diesel Issued Ltr"])
        hmr["Month Start"] = pd.to_datetime(hmr["Month Start"])
    if bd is not None:
        bd = _to_numbers(bd, ["Breakdown Hours", "Breakdown Events"])
        bd["Month Start"] = pd.to_datetime(bd["Month Start"])
    if cov is not None:
        cov = _to_numbers(cov, ["Expected Days", "Entry Days"])
        cov["Month Start"] = pd.to_datetime(cov["Month Start"])

    all_months = pd.concat([f["Month Start"] for f in (km, hmr, bd) if f is not None])
    month_labels = (all_months.sort_values().dt.strftime("%b-%Y").drop_duplicates().tolist())

    # Inner navigation is intentionally limited to this Performance Meter tab.
    st.markdown("""
    <style>
    .pm-hero{padding:20px 24px;border-radius:16px;background:linear-gradient(115deg,#10243b 0%,#174b67 58%,#167b80 100%);color:#fff;margin:4px 0 18px 0;border:1px solid rgba(255,255,255,.12)}
    .pm-hero-title{font-size:23px;font-weight:750;letter-spacing:.2px;margin-bottom:5px}
    .pm-hero-sub{font-size:13px;opacity:.86;line-height:1.5}
    .pm-section-title{font-size:20px;font-weight:750;padding:12px 15px;margin:4px 0 8px;border-left:4px solid #168b91;background:linear-gradient(90deg,rgba(22,139,145,.12),rgba(22,139,145,0));border-radius:0 10px 10px 0}
    .pm-ranking-heading{font-size:12px;font-weight:800;letter-spacing:.7px;padding:10px 12px;margin:8px 0;border-radius:9px}
    .pm-risk-card{padding:12px 14px;margin:9px 0;border:1px solid rgba(239,68,68,.22);border-radius:12px;background:rgba(239,68,68,.045)}
    .pm-risk-top{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:9px}
    .pm-risk-machine{font-size:13px;font-weight:800;overflow-wrap:anywhere}
    .pm-risk-score{font-size:15px;font-weight:900;color:#dc5555;white-space:nowrap}
    .pm-risk-track{height:9px;background:rgba(148,163,184,.22);border-radius:99px;overflow:hidden}
    .pm-risk-fill{height:100%;border-radius:99px;background:linear-gradient(90deg,#f59e0b,#dc2626)}
    .pm-risk-meta{display:flex;justify-content:space-between;gap:8px;margin-top:7px;font-size:11px;opacity:.78}
    .pm-podium{min-height:190px;padding:15px 10px 13px;border-radius:15px;text-align:center;margin:8px 0 14px;border:1px solid rgba(100,116,139,.22);box-shadow:0 7px 18px rgba(15,23,42,.08);display:flex;flex-direction:column;align-items:center;justify-content:center;overflow:hidden}
    .pm-podium-medal{font-size:32px;line-height:1.15;margin-bottom:5px}
    .pm-podium-place{font-size:10px;font-weight:850;letter-spacing:1.3px;opacity:.78;margin-bottom:8px}
    .pm-podium-name{font-size:14px;font-weight:850;line-height:1.3;overflow-wrap:anywhere;max-width:100%;margin:0 0 10px}
    .pm-podium-value{font-size:22px;font-weight:850;line-height:1.1;font-variant-numeric:tabular-nums}
    .pm-podium-label{font-size:10px;font-weight:650;opacity:.72;margin-top:4px}
    .pm-gold{background:linear-gradient(150deg,rgba(255,215,105,.28),rgba(245,158,11,.08));border-color:rgba(217,160,35,.48);color:var(--text-color)}
    .pm-silver{background:linear-gradient(150deg,rgba(203,213,225,.35),rgba(148,163,184,.08));border-color:rgba(148,163,184,.5);color:var(--text-color)}
    .pm-bronze{background:linear-gradient(150deg,rgba(217,145,99,.24),rgba(180,83,9,.07));border-color:rgba(180,103,56,.4);color:var(--text-color)}
    .pm-place-1{min-height:210px;transform:translateY(-4px)}
    @media(max-width:700px){.pm-podium{min-height:165px;padding:11px 6px}.pm-podium-name{font-size:12px}.pm-podium-value{font-size:18px}.pm-podium-medal{font-size:27px}}
    .pm-best{background:rgba(22,150,110,.12);color:#16835f;border:1px solid rgba(22,150,110,.22)}
    .pm-worst{background:rgba(210,75,75,.10);color:#c14b4b;border:1px solid rgba(210,75,75,.20)}
    div[data-testid="stTabs"] button[role="tab"]{border-radius:10px 10px 0 0;padding:11px 18px;font-weight:700}
    div[data-testid="stTabs"] button[aria-selected="true"]{background:rgba(22,139,145,.13);border-bottom:3px solid #168b91}
    </style>
    <div class="pm-hero"><div class="pm-hero-title">Performance Meter</div>
    <div class="pm-hero-sub">Machine rankings across the selected period · HMR efficiency first, KMR efficiency second, followed by breakdown performance. Lower diesel rates and fewer breakdown hours are better.</div></div>
    """, unsafe_allow_html=True)

    # ---- shared controls ----
    st.markdown("#### Analysis controls")
    f1, f2, f2b, f3 = st.columns([3, 1, 1, 1])
    with f1:
        picked = st.multiselect("Reporting period", month_labels, default=month_labels, key="pm_months")
    with f2b:
        min_hmr = st.number_input("Minimum HMR", min_value=0, value=MIN_HMR_TO_RANK,
                                  step=10, key="pm_minhmr",
                                  help="Minimum running hours required for a machine to enter the ranking.")
    with f2:
        min_km = st.number_input("Minimum KMR", min_value=0, value=MIN_KM_TO_RANK,
                                 step=50, key="pm_minkm",
                                 help="Minimum kilometres required for a machine to enter the ranking.")
    with f3:
        st.write("")
        if st.button("↻ Reload", key="pm_reload", use_container_width=True):
            load_view.clear()
            st.rerun()
    if not picked:
        st.info("Select at least one month to view the rankings.")
        return

    def in_months(frame):
        return frame[frame["Month Start"].dt.strftime("%b-%Y").isin(picked)]

    st.markdown("---")
    meter_tabs = st.tabs(["🏗️  HMR · Per Running Hour", "🚛  KMR · Per Kilometre", "🔧  Breakdown"])
    with meter_tabs[0]:
        _diesel_section(
            hmr, in_months, "Total HMR", "Diesel per Hour", "Ltr / hr", min_hmr,
            title="🏗️ HMR Machines · Diesel per Running Hour",
            caption="Diesel issued divided by recorded running hours. Lower litres per hour indicates a lower diesel issue rate. Compare like-for-like machine types; different equipment has different operating characteristics.",
            missing_msg="Run analysis_05_performance_meter.sql in SSMS to create the diesel/hour view.",
        )
    with meter_tabs[1]:
        _diesel_section(
            km, in_months, "Total KM", "Diesel per KM", "Ltr / km", min_km,
            title="🚛 KMR Machines · Diesel per Kilometre",
            caption="Diesel issued divided by recorded kilometres. Lower litres per kilometre indicates a lower diesel issue rate. Diesel fill timing can affect monthly readings, so selecting multiple months gives a broader view.",
            missing_msg="Run analysis_05_performance_meter.sql in SSMS to create the diesel/km view.",
            inverse_col="KM per Ltr", inverse_label="km / ltr",
        )
    with meter_tabs[2]:
        _breakdown_meter_section(bd, cov, in_months)


# ------------------------------------------------------------
# REGISTRY - one line per analysis tab
# ------------------------------------------------------------

ANALYSES = [
    ("🚜 Machine Performance", render_machine_performance),
    ("⛽ Diesel Average", render_diesel_avg),
    ("🚨 Breakdown & Limit", render_breakdown_limit),
    ("🏗️ Diesel Avg: Machine & Site", render_diesel_comparison),
    ("🏁 Performance Meter", render_performance_meter),
]


def render_analysis_tabs(conn_str: str):
    """Draws one sub-tab per analysis."""
    names = [name for name, _fn in ANALYSES]
    for tab, (_name, fn) in zip(st.tabs(names), ANALYSES):
        with tab:
            fn(conn_str)