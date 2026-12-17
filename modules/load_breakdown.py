"""
load_breakdown_limits.py

Loads the ALLOWED BREAKDOWN HOURS PER MONTH of every machine into
dbo.breakdown_limit, so the dashboard can tell which machines exceed it.

TWO RUNS
  RUN 1 - Breakdown_Limits.xlsx does not exist yet:
          the script creates it with all machine UIDs from dbo.raw_fetched in
          column A and an empty column B "Allowed Breakdown Hours / Month"
          (limits already saved are filled in).
          -> Type the allowed hours for each machine (a number, e.g. 48).
             Same limit for many machines? Type it once and drag the cell down.
  RUN 2 - the file exists: the script reloads dbo.breakdown_limit from it.
          Machines with an empty cell get no limit (shown as "Limit not set").

The Excel file is the master copy - keep it and edit it when a limit changes.
Later this can be replaced by the PO register column
"Monthly Breakdown Hour Allowed"; the SQL views do not change.

After loading, click "Reload from SQL" on the dashboard.

pip install pyodbc openpyxl
"""

import re
from pathlib import Path

import pyodbc
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ============================== CONFIG ==============================
CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=localhost;"
    "DATABASE=logsheet_analysis;"
    "Trusted_Connection=yes;"
    "TrustServerCertificate=yes;"
)
import config   # folders are set in config.py

LIMIT_FILE = config.WORKSHEETS_DIR / "Breakdown_Limits.xlsx"
SHEET_NAME = "Breakdown_Limits"
HEADER_B = "Allowed Breakdown Hours / Month"
# ====================================================================


def clean(v) -> str:
    return re.sub(r"\s+", " ", str(v).strip()) if v is not None else ""


def to_hours(v):
    """Number from the cell (also accepts '48 hrs' / '48,5'); None if empty or unreadable."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"\d+(?:[.,]\d+)?", str(v))
    return float(m.group(0).replace(",", ".")) if m else None


def make_template(cur) -> None:
    cur.execute(
        "SELECT DISTINCT LTRIM(RTRIM(uid)) FROM dbo.raw_fetched "
        "WHERE NULLIF(LTRIM(RTRIM(uid)), '') IS NOT NULL ORDER BY 1"
    )
    uids = [r[0] for r in cur.fetchall()]
    cur.execute("SELECT UID, Allowed_Hours FROM dbo.breakdown_limit")
    existing = {u: float(h) for u, h in cur.fetchall()}

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(["UID", HEADER_B])
    for c in (1, 2):
        ws.cell(row=1, column=c).font = Font(bold=True)
    for uid in uids:
        ws.append([uid, existing.get(uid)])
    ws.freeze_panes = "A2"
    ws.column_dimensions[get_column_letter(1)].width = 55
    ws.column_dimensions[get_column_letter(2)].width = 34
    wb.save(LIMIT_FILE)
    print(f"Created template with {len(uids)} machine(s):\n  {LIMIT_FILE}")
    print("Fill column B with the allowed hours, save, then run this script again.")


def load_limits(cur) -> None:
    wb = load_workbook(LIMIT_FILE, data_only=True)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb[wb.sheetnames[0]]

    rows, bad = {}, []
    for row in ws.iter_rows(min_row=2, values_only=True):
        uid = clean(row[0]) if len(row) > 0 else ""
        raw = row[1] if len(row) > 1 else None
        if not uid or raw is None or clean(raw) == "":
            continue
        hours = to_hours(raw)
        if hours is None or hours < 0:
            bad.append((uid, raw))
            continue
        rows[uid] = hours

    cur.execute("DELETE FROM dbo.breakdown_limit")
    if rows:
        cur.fast_executemany = True
        cur.executemany(
            "INSERT INTO dbo.breakdown_limit (UID, Allowed_Hours) VALUES (?, ?)",
            list(rows.items()),
        )
    cur.connection.commit()
    print(f"Loaded {len(rows)} limit(s) from {LIMIT_FILE.name}")
    for uid, raw in bad:
        print(f"   ! could not read '{raw}' for {uid} - skipped")

    cur.execute(
        "SELECT DISTINCT LTRIM(RTRIM(r.uid)) FROM dbo.raw_fetched r "
        "WHERE NULLIF(LTRIM(RTRIM(r.uid)), '') IS NOT NULL "
        "AND NOT EXISTS (SELECT 1 FROM dbo.breakdown_limit l WHERE l.UID = LTRIM(RTRIM(r.uid))) "
        "ORDER BY 1"
    )
    no_limit = [r[0] for r in cur.fetchall()]
    cur.execute(
        "SELECT l.UID FROM dbo.breakdown_limit l "
        "WHERE NOT EXISTS (SELECT 1 FROM dbo.raw_fetched r WHERE LTRIM(RTRIM(r.uid)) = l.UID) "
        "ORDER BY 1"
    )
    not_in_data = [r[0] for r in cur.fetchall()]

    print(f"\nMachines in the data WITHOUT a limit: {len(no_limit)}")
    for u in no_limit:
        print(f"   - {u}")
    if not_in_data:
        print(f"\nUIDs in the Excel that are NOT in the data (check spelling): {len(not_in_data)}")
        for u in not_in_data:
            print(f"   - {u}")


def main() -> None:
    conn = pyodbc.connect(CONN_STR)
    try:
        cur = conn.cursor()
        if LIMIT_FILE.exists():
            load_limits(cur)
        else:
            make_template(cur)
    finally:
        conn.close()


if __name__ == "__main__":
    main()
