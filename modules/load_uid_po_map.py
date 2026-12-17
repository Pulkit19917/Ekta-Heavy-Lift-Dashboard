"""
load_uid_po_map.py

Links every machine (UID) to its PO number(s), so the Monthly Summary tab can
show them in the "Doc" column.

HOW IT WORKS (two runs)
  RUN 1  - the Excel file does not exist yet:
           the script creates UID_PO_Map.xlsx with ALL machine UIDs found in
           dbo.raw_fetched (and any PO already saved) in column A, and an empty
           "PO Number" column B.
           -> You fill column B (copy the PO Number from your PO register).
              Several POs for one machine: write them in the same cell separated
              by commas, or add another row with the same UID.
  RUN 2+ - the file exists:
           the script reads it and reloads dbo.uid_po_map (the Excel file is
           the master copy, so keep it). It then reports machines still
           without a PO and PO rows whose UID is not in the data.

After loading, click "Reload from SQL" on the dashboard.

Requires: dbo.uid_po_map to exist (4.0 in logsheet_analysis_full_clean.sql)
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

MAP_FILE = config.WORKSHEETS_DIR / "UID_PO_Map.xlsx"
SHEET_NAME = "UID_PO_Map"
# ====================================================================


def clean(v) -> str:
    return re.sub(r"\s+", " ", str(v).strip()) if v is not None else ""


def make_template(cur) -> None:
    cur.execute(
        "SELECT DISTINCT LTRIM(RTRIM(uid)) FROM dbo.raw_fetched "
        "WHERE NULLIF(LTRIM(RTRIM(uid)), '') IS NOT NULL ORDER BY 1"
    )
    uids = [r[0] for r in cur.fetchall()]

    cur.execute("SELECT UID, PO_Number FROM dbo.uid_po_map ORDER BY UID, PO_Number")
    existing = {}
    for uid, po in cur.fetchall():
        existing.setdefault(uid, []).append(po)

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(["UID", "PO Number"])
    for c in (1, 2):
        ws.cell(row=1, column=c).font = Font(bold=True)
    for uid in uids:
        ws.append([uid, ", ".join(existing.get(uid, []))])
    ws.freeze_panes = "A2"
    ws.column_dimensions[get_column_letter(1)].width = 55
    ws.column_dimensions[get_column_letter(2)].width = 45
    wb.save(MAP_FILE)

    print(f"Created template with {len(uids)} machine(s):\n  {MAP_FILE}")
    print("Fill the 'PO Number' column, save, then run this script again.")


def load_map(cur) -> None:
    wb = load_workbook(MAP_FILE, data_only=True)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb[wb.sheetnames[0]]

    pairs, seen = [], set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        uid = clean(row[0]) if len(row) > 0 else ""
        cell = row[1] if len(row) > 1 else None
        if not uid or cell is None:
            continue
        for po in re.split(r"[,;\n]+", str(cell)):
            po = clean(po)
            if po and (uid, po) not in seen:
                seen.add((uid, po))
                pairs.append((uid, po))

    cur.execute("DELETE FROM dbo.uid_po_map")
    if pairs:
        cur.fast_executemany = True
        cur.executemany("INSERT INTO dbo.uid_po_map (UID, PO_Number) VALUES (?, ?)", pairs)
    cur.connection.commit()
    print(f"Loaded {len(pairs)} UID/PO pair(s) from {MAP_FILE.name}")

    cur.execute(
        "SELECT DISTINCT LTRIM(RTRIM(r.uid)) FROM dbo.raw_fetched r "
        "WHERE NULLIF(LTRIM(RTRIM(r.uid)), '') IS NOT NULL "
        "AND NOT EXISTS (SELECT 1 FROM dbo.uid_po_map m WHERE m.UID = LTRIM(RTRIM(r.uid))) "
        "ORDER BY 1"
    )
    no_po = [r[0] for r in cur.fetchall()]
    cur.execute(
        "SELECT DISTINCT m.UID FROM dbo.uid_po_map m "
        "WHERE NOT EXISTS (SELECT 1 FROM dbo.raw_fetched r WHERE LTRIM(RTRIM(r.uid)) = m.UID) "
        "ORDER BY 1"
    )
    not_in_data = [r[0] for r in cur.fetchall()]

    print(f"\nMachines in the data WITHOUT a PO: {len(no_po)}")
    for u in no_po:
        print(f"   - {u}")
    if not_in_data:
        print(f"\nUIDs in the Excel that are NOT in the data (check spelling): {len(not_in_data)}")
        for u in not_in_data:
            print(f"   - {u}")


def main() -> None:
    conn = pyodbc.connect(CONN_STR)
    try:
        cur = conn.cursor()
        if MAP_FILE.exists():
            load_map(cur)
        else:
            make_template(cur)
    finally:
        conn.close()


if __name__ == "__main__":
    main()
