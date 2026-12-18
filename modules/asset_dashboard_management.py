"""
Ekta Live - Asset Dashboard (read-only, card layout, no map)
------------------------------------------------------------
- Machine is the first column; click a machine to open its site-movement history.
- Current site is sourced from PO_Register.xlsx on every dashboard rerun.
- Filter with the Machine and Site drop-downs.
- There are NO Register Vehicle / Deregister Vehicle buttons: this page only shows data.

Keep PO_Register.xlsx in the same folder as this file / Live_A.py.
Expected PO columns: Machine and Site (or Current site).
"""
from pathlib import Path
import re
from datetime import date
from html import escape
from urllib.parse import quote

import pandas as pd
import streamlit as st

import ui_kit   # shared drop-down helper (ui_kit.py, same folder)

import config   # every folder setting lives in config.py

BASE_DIR = config.WORKSHEETS_DIR   # asset_register.xlsx, PO_Register.xlsx ... live in the Worksheets folder
ASSET_FILE = BASE_DIR / "asset_register.xlsx"
HISTORY_FILE = BASE_DIR / "asset_site_history.xlsx"
PO_REGISTER_CANDIDATES = [
    BASE_DIR / "PO_Register.xlsx",
    BASE_DIR / "PO_Register.xlsm",
    BASE_DIR / "PO_Register.csv",
    BASE_DIR / "PO Register.xlsx",
    BASE_DIR / "PO Register.xlsm",
    BASE_DIR / "PO Register.csv",
]
ASSET_COLUMNS = ["Machine", "Current site", "Vehicle No", "Chassis Number", "Model", "Type"]
HISTORY_COLUMNS = [
    "Machine", "Vehicle No", "Chassis Number", "Model", "Type",
    "Site", "Start Date", "End Date", "Movement Status",
]
# PO_Register.xlsx -> Sheet1 column aliases.
# Sheet1 contains TWO Machine columns:
#   Column A = combined Site-Machine key (not used for dashboard display)
#   Column F = actual machine name (used by the dashboard)
ALIASES = {
    "Machine": ["machine", "asset", "equipment", "equipment name", "machine name", "asset name"],
    "Current site": ["current site", "site", "location", "present site", "site name", "deployed site"],
    "Vehicle No": ["vehicle no", "vehical no", "vehicle number", "vehical number",
                   "vehicle", "registration no", "registration number", "reg no"],
    "Chassis Number": ["chassis number", "chassis numb", "chassis no", "chassis",
                       "serial number", "serial no"],
    "Model": ["model", "model year", "year", "manufacturing year", "make/model"],
    "Type": ["type", "asset type", "machine type", "equipment type", "category"],
}


def _norm(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").strip().lower()).strip()


def _find_source_file():
    for candidate in PO_REGISTER_CANDIDATES:
        if candidate.exists():
            return candidate
    try:
        for path in BASE_DIR.iterdir():
            if path.is_file() and "po" in path.stem.lower() and "register" in path.stem.lower():
                if path.suffix.lower() in {".xlsx", ".xlsm", ".csv"}:
                    return path
    except Exception:
        pass
    return None


def _read_po_register(path):
    """Read the fleet register from Sheet1 (not Diesel Sites or another tab)."""
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, dtype=str).fillna("")

    book = pd.ExcelFile(path)
    # The supplied PO_Register workbook stores fleet details on Sheet1.
    # Keep a fallback for older workbooks that used a PO Register tab.
    sheet = next(
        (s for s in book.sheet_names if _norm(s) == "sheet1"),
        next(
            (s for s in book.sheet_names if _norm(s) in {"po register", "poregister"}),
            book.sheet_names[0],
        ),
    )
    return pd.read_excel(path, sheet_name=sheet, dtype=str).fillna("")


def _column_for(df, canonical):
    """
    Resolve a source column while handling Excel's duplicate Machine headers.
    Pandas renames the second duplicate header to MACHINE.1; for Machine,
    prefer the LAST matching column because Sheet1 column F is the actual
    machine name, while column A is the combined Site-Machine key.
    """
    matches = []
    for col in df.columns:
        # Remove pandas' duplicate-header suffix (for example MACHINE.1).
        col_text = re.sub(r"\.\d+$", "", str(col).strip())
        normalized_col = _norm(col_text)
        if any(normalized_col == _norm(alias) for alias in ALIASES[canonical]):
            matches.append(col)

    if not matches:
        return None

    if canonical == "Machine":
        return matches[-1]
    return matches[0]


def _load_history():
    if HISTORY_FILE.exists():
        try:
            hist = pd.read_excel(HISTORY_FILE, dtype=str).fillna("")
            for col in HISTORY_COLUMNS:
                if col not in hist.columns:
                    hist[col] = ""
            return hist[HISTORY_COLUMNS]
        except Exception:
            pass
    return pd.DataFrame(columns=HISTORY_COLUMNS)


def _load_manual_details():
    if ASSET_FILE.exists():
        try:
            old = pd.read_excel(ASSET_FILE, dtype=str).fillna("")
            if "Site" in old.columns and "Current site" not in old.columns:
                old = old.rename(columns={"Site": "Current site"})
            for col in ASSET_COLUMNS:
                if col not in old.columns:
                    old[col] = ""
            return old[ASSET_COLUMNS]
        except Exception:
            pass
    return pd.DataFrame(columns=ASSET_COLUMNS)


def _load_assets_from_po():
    source = _find_source_file()
    if source is None:
        return pd.DataFrame(columns=ASSET_COLUMNS), None, (
            "PO_Register was not found. Put PO_Register.xlsx in the same folder as Live_A.py "
            "or asset_dashboard.py."
        )
    try:
        po = _read_po_register(source)
    except Exception as exc:
        return pd.DataFrame(columns=ASSET_COLUMNS), source, f"Could not read {source.name}: {exc}"

    machine_col = _column_for(po, "Machine")
    site_col = _column_for(po, "Current site")
    if machine_col is None or site_col is None:
        return pd.DataFrame(columns=ASSET_COLUMNS), source, (
            f"{source.name} needs a Machine and Site/Current site column. "
            f"Found: {', '.join(map(str, po.columns))}"
        )

    manual = _load_manual_details()
    detail_by_machine = {}
    for _, row in manual.iterrows():
        key = _norm(row["Machine"])
        if key:
            detail_by_machine[key] = row

    records = []
    for _, row in po.iterrows():
        machine = str(row.get(machine_col, "") or "").strip()
        site = str(row.get(site_col, "") or "").strip()
        if not machine or machine.lower() == "nan":
            continue
        key = _norm(machine)
        details = detail_by_machine.get(key)
        saved_site = str(details.get("Current site", "") or "").strip() if details is not None else ""
        record = {"Machine": machine, "Current site": site}   # always the PO Register site
        for field in ["Vehicle No", "Chassis Number", "Model", "Type"]:
            po_col = _column_for(po, field)
            val = str(row.get(po_col, "") or "").strip() if po_col else ""
            if not val and details is not None:
                val = str(details.get(field, "") or "").strip()
            record[field] = val
        records.append(record)

    assets = pd.DataFrame(records, columns=ASSET_COLUMNS)
    if not assets.empty:
        assets = assets.drop_duplicates(subset=["Machine"], keep="last").reset_index(drop=True)
    return assets, source, None


def _get_asset(assets, machine):
    key = _norm(machine)
    hits = assets[assets["Machine"].map(_norm) == key]
    return hits.iloc[0].to_dict() if not hits.empty else None


def render_asset_dashboard(sql_conn_str=None):
    """Compatible with Live_A.py call: render_asset_dashboard(SQL_CONN_STR)."""
    
    # Initialize state for tracking active machine history view internally
    if "selected_machine_history" not in st.session_state:
        st.session_state["selected_machine_history"] = None

    assets, source, error = _load_assets_from_po()
    if error:
        st.error(error)
        st.info("Required source columns: Machine and Site (or Current site).")
        return

    # If a machine is selected for history viewing, render it in a clean card layout
    machine_name = st.session_state["selected_machine_history"]
    if machine_name:
        st.markdown(f"## 📜 Asset History & Tracking: **{machine_name}**")
        
        if st.button("← Back to Asset Dashboard", type="secondary"):
            st.session_state["selected_machine_history"] = None
            st.rerun()

        st.divider()

        asset_info = _get_asset(assets, machine_name) if machine_name else None
        if asset_info:
            st.markdown("### 📋 Current Asset Specification")
            cols = st.columns(len(ASSET_COLUMNS))
            for i, col_name in enumerate(ASSET_COLUMNS):
                with cols[i]:
                    val = str(asset_info.get(col_name, "-") or "-")
                    st.metric(col_name, val)
            st.divider()

        st.markdown("### 🔄 Complete Site Movement Timeline")
        history = _load_history()
        if not history.empty and machine_name:
            machine_hist = history[history["Machine"].map(_norm) == _norm(machine_name)]
        else:
            machine_hist = pd.DataFrame(columns=HISTORY_COLUMNS)

        if machine_hist.empty:
            st.info(f"No history records found for machine: {machine_name}")
        else:
            st.dataframe(machine_hist, use_container_width=True, hide_index=True)
            st.download_button(
                "📥 Download Machine History (CSV)",
                data=machine_hist.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"history_{quote(machine_name, safe='')}.csv" if machine_name else "machine_history.csv",
                mime="text/csv",
            )
        return

    # Main Header & Custom CSS for modern card styling
    st.markdown(
        """
        <style>
        .asset-card {
            background-color: #ffffff;
            border: 1px solid #e1e8e5;
            border-left: 5px solid #0e3d30;
            border-radius: 10px;
            padding: 14px 18px;
            margin-bottom: 12px;
            box-shadow: 0 2px 6px rgba(0,0,0,0.03);
        }
        .asset-label {
            font-size: 0.75rem;
            text-transform: uppercase;
            color: #5c7069;
            font-weight: 700;
            letter-spacing: 0.5px;
        }
        .asset-val {
            font-size: 0.95rem;
            color: #0e3d30;
            font-weight: 700;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("## 🚜 Fleet Overview")
    st.caption(
        "Read-only overview of the active fleet, current site assignments and machine history. "
        "Machine details refresh from PO_Register.xlsx → Sheet1."
    )

    # Top KPI Metrics Row
    total_mach = len(assets)
    deployed_mach = int(assets["Current site"].astype(str).str.strip().ne("").sum())
    unassigned_mach = total_mach - deployed_mach

    kpi1, kpi2, kpi3 = st.columns(3)
    with kpi1:
        st.metric("Total Fleet", total_mach)
    with kpi2:
        st.metric("Currently Deployed", deployed_mach)
    with kpi3:
        st.metric("Unassigned / Yard", unassigned_mach)

    st.divider()

    dashboard_tab = st.container()

    # Dashboard tab: Modern Card Layout with Search Filter
    with dashboard_tab:
        col_s1, col_s2, col_s3 = st.columns([2, 2, 1])
        with col_s1:
            machine_pick = ui_kit.dropdown("🔍 Machine", assets["Machine"], key="dash_fleet_machine",
                                           all_label="All machines")
        with col_s2:
            site_pick = ui_kit.dropdown("📍 Site", assets["Current site"], key="dash_fleet_site",
                                        all_label="All sites")

        view_assets = assets.copy()
        if machine_pick:
            view_assets = view_assets[view_assets["Machine"].astype(str).str.strip() == machine_pick]
        if site_pick:
            view_assets = view_assets[view_assets["Current site"].astype(str).str.strip() == site_pick]

        with col_s3:
            st.markdown("<br>", unsafe_allow_html=True)
            st.write(f"**Total Shown:** {len(view_assets)}")

        if assets.empty:
            st.info("No assets found in PO Register.")
        else:
            if view_assets.empty:
                st.warning("No matching machines found.")
            else:
                for _, row in view_assets.iterrows():
                    machine = str(row.get("Machine", "")).strip()
                    if not machine:
                        continue
                    
                    site_val = str(row.get("Current site", "")).strip() or "⚠️ Unassigned"
                    veh_val = str(row.get("Vehicle No", "")).strip() or "-"
                    chassis_val = str(row.get("Chassis Number", "")).strip() or "-"
                    model_val = str(row.get("Model", "")).strip() or "-"
                    type_val = str(row.get("Type", "")).strip() or "-"

                    with st.container():
                        c1, c2, c3, c4, c5, c6 = st.columns([2.2, 1.8, 1.2, 1.5, 1.2, 1.1])
                        with c1:
                            if st.button(f"🚜 {machine}", key=f"card_mach_{machine}", use_container_width=True):
                                st.session_state["selected_machine_history"] = machine
                                st.rerun()
                        with c2:
                            st.markdown(f'<div class="asset-label">Current Site</div><div class="asset-val">📍 {site_val}</div>', unsafe_allow_html=True)
                        with c3:
                            st.markdown(f'<div class="asset-label">Vehicle No</div><div class="asset-val">{veh_val}</div>', unsafe_allow_html=True)
                        with c4:
                            st.markdown(f'<div class="asset-label">Chassis No</div><div class="asset-val">{chassis_val}</div>', unsafe_allow_html=True)
                        with c5:
                            st.markdown(f'<div class="asset-label">Model</div><div class="asset-val">{model_val}</div>', unsafe_allow_html=True)
                        with c6:
                            st.markdown(f'<div class="asset-label">Type</div><div class="asset-val">{type_val}</div>', unsafe_allow_html=True)
                        st.markdown("<hr style='margin: 8px 0px; border-color: rgba(128,128,128,0.2);'>", unsafe_allow_html=True)


if __name__ == "__main__":
    st.set_page_config(page_title="Ekta Asset Dashboard", page_icon="🚜", layout="wide")
    render_asset_dashboard()