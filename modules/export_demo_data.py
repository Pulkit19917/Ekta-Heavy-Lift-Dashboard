"""Run on your PC:  py export_demo_data.py
Saves each dashboard view to <project>/demo_data as a CSV file."""
import pandas as pd
import pyodbc

import config
import demo_data

VIEWS = ["vw_monthly_summary", "vw_diesel_hmr_monthly", "vw_diesel_km_monthly",
         "vw_breakdown_monthly", "vw_breakdown_events", "vw_coverage_monthly"]

demo_data.DEMO_DIR.mkdir(exist_ok=True)
conn = pyodbc.connect(config.SQL_CONN_STR)
for view in VIEWS:
    try:
        df = pd.read_sql(f"SELECT * FROM dbo.{view}", conn)
        df.to_csv(demo_data.DEMO_DIR / f"{view}.csv", index=False)
        print(f"OK      {view}: {len(df)} rows")
    except Exception as e:
        print(f"SKIPPED {view}: {e}")
conn.close()
