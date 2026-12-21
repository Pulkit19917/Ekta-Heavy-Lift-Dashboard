"""Run on your PC:  py export_demo_data.py
Saves each dashboard view to <project>/demo_data as a CSV file."""
import pandas as pd
import pyodbc

import config
import demo_data

VIEWS = ["vw_monthly_summary", "vw_diesel_hmr_monthly", "vw_diesel_km_monthly",
         "vw_breakdown_monthly", "vw_breakdown_events", "vw_coverage_monthly"]

demo_data.DEMO_DIR.mkdir(exist_ok=True)


def export_po_snapshots():
    """The PO register (Excel) is never uploaded to GitHub. Instead two SMALL files are published, so the
    online Breakdown & Limit tab still has the allowed hours:
        po_limits.csv  - machine key + allowed breakdown hours
        om_sites.csv   - the O&M site names"""
    try:
        import analysis_tabs
    except Exception as e:
        print(f"SKIPPED PO snapshots: could not load analysis_tabs ({e})")
        return
    candidates = analysis_tabs._po_candidates()
    if not candidates:
        print(f"SKIPPED PO snapshots: no PO register found in {config.WORKSHEETS_DIR}")
        return
    for cand in candidates:                       # same rule as the dashboard: first file with the right columns
        try:
            po = analysis_tabs._read_po_limits(str(cand))
            po.to_csv(demo_data.DEMO_DIR / "po_limits.csv", index=False)
            print(f"OK      po_limits: {len(po)} machines (from {cand.name})")
            break
        except Exception as e:
            print(f"SKIPPED po_limits from {cand.name}: {e}")
    for cand in candidates:
        try:
            names = analysis_tabs._read_om_sites(str(cand))
        except Exception as e:
            print(f"SKIPPED om_sites from {cand.name}: {e}")
            continue
        if names is not None:
            pd.DataFrame({"Site": names}).to_csv(demo_data.DEMO_DIR / "om_sites.csv", index=False)
            print(f"OK      om_sites: {len(names)} sites (from {cand.name})")
            break


export_po_snapshots()

conn = pyodbc.connect(config.SQL_CONN_STR)
for view in VIEWS:
    try:
        df = pd.read_sql(f"SELECT * FROM dbo.{view}", conn)
        df.to_csv(demo_data.DEMO_DIR / f"{view}.csv", index=False)
        print(f"OK      {view}: {len(df)} rows")
    except Exception as e:
        print(f"SKIPPED {view}: {e}")
conn.close()
