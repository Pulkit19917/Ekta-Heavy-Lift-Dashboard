"""
load_fetched.py - copy the "Fetched" tab of Recheck.xlsx into SQL Server (table raw_fetched).

SAFE BY DEFAULT
    py load_fetched.py                 only READS the Excel and shows what it WOULD do. Changes nothing.
    py load_fetched.py --load          actually loads into SQL Server (asks you to confirm first).

Useful options
    --month 2026-09 --date-col date    keep only rows of that month (use your real date column name)
    --month 2026-08:2026-09 --date-col date    keep a RANGE of months (August and September)
    --file Recheck.xlsx --sheet Fetched
    --table raw_fetched

What the loaded table looks like (and why)
    * Every Excel column becomes a text column. "raw" means "exactly as it came in" - no guessing.
      Numbers and dates are converted later, in the clean step, where mistakes can be counted.
    * A column called source_row is added: the row number in the Excel sheet. SQL tables have no
      built-in order, so this is how "keep the LATER row when there are duplicates" becomes possible.
    * The table is rebuilt every time, so loading twice never creates double rows.

You need:  pip install pandas openpyxl pyodbc     (and "ODBC Driver 17 for SQL Server", which you already use)
"""
import argparse
import re
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
def conn_str(server: str, database: str) -> str:
    return (f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={server};"
            f"DATABASE={database};Trusted_Connection=yes;")


# ----------------------------------------------------------------------------
# Reading the Excel
# ----------------------------------------------------------------------------
def clean_name(name: str, used: set) -> str:
    """Column heading -> a safe SQL name: lower case, letters/digits/underscores only, unique."""
    n = re.sub(r"[^0-9a-zA-Z]+", "_", str(name).strip()).strip("_").lower() or "col"
    if n[0].isdigit():
        n = "c_" + n
    base, i = n, 2
    while n in used:
        n, i = f"{base}_{i}", i + 1
    used.add(n)
    return n


def parse_dates(series: pd.Series) -> pd.Series:
    """Excel dates arrive as 2026-09-03 00:00:00; typed text like 03/09/2026 is read day-first."""
    d = pd.to_datetime(series, errors="coerce", format="ISO8601")
    todo = d.isna() & series.notna()
    if todo.any():
        d[todo] = pd.to_datetime(series[todo], errors="coerce", dayfirst=True)
    return d


def find_file(name: str) -> Path:
    """Full path -> used as given. Otherwise look next to this script, in the folder you ran it from,
    and in the project folders above it (also their 'Worksheets' folder). First match wins."""
    p = Path(name)
    if p.is_absolute():
        return p
    for root in [HERE, Path.cwd()] + list(HERE.parents)[:3]:
        for sub in ("", "Worksheets"):
            candidate = root / sub / name
            if candidate.is_file():
                return candidate
    return HERE / name


def read_fetched(path: Path, sheet: str):
    if not path.is_file():
        sys.exit(f"ERROR: '{path.name}' was not found next to this script, in the project folder or in its "
                 f"Worksheets folder. Put it in one of those, or use --file with the full path.")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    except ValueError as e:
        sys.exit(f"ERROR: could not open sheet '{sheet}' ({e}). Use --sheet to give the exact tab name.")
    except PermissionError:
        sys.exit(f"ERROR: '{path.name}' is open in Excel. Close it and run again.")

    df = df.dropna(axis=1, how="all")                       # columns with no heading and no data
    df["source_row"] = df.index + 2                          # Excel row number (row 1 is the heading)
    df = df.dropna(how="all", subset=[c for c in df.columns if c != "source_row"])   # blank rows

    used = set()
    mapping = {c: ("source_row" if c == "source_row" else clean_name(c, used)) for c in df.columns}
    df = df.rename(columns=mapping)
    for c in df.columns:
        if c != "source_row":
            df[c] = df[c].str.strip()
    return df, mapping


def filter_month(df, date_col, month):
    if date_col not in df.columns:
        sys.exit(f"ERROR: --date-col '{date_col}' is not a column. Columns are: {', '.join(df.columns)}")
    d = parse_dates(df[date_col])
    bad = int(d.isna().sum())
    lo, _, hi = month.partition(":")                          # "2026-09"  or a range  "2026-08:2026-09"
    hi = hi or lo
    ym = d.dt.strftime("%Y-%m").fillna("")
    keep = ((ym >= lo) & (ym <= hi)) | d.isna()               # unreadable dates are KEPT, never silently dropped
    print(f"\nMonth filter {month}: kept {int(keep.sum())} of {len(df)} rows "
          f"({bad} rows have an unreadable date and were kept so you can see them).")
    return df[keep]


# ----------------------------------------------------------------------------
# Report (what the load would do)
# ----------------------------------------------------------------------------
def report(df, mapping, table):
    print(f"\nRows to load : {len(df)}")
    print(f"Table        : dbo.{table}  (will be rebuilt)")
    print("\nColumn names in SQL (left = your Excel heading, right = SQL name):")
    for old, new in mapping.items():
        if new != "source_row":
            print(f"   {str(old):<28} ->  {new}")
    print("   (plus source_row = the row number in the Excel sheet)")
    for c in [c for c in df.columns if "date" in c]:
        d = parse_dates(df[c])
        if d.notna().any():
            print(f"\nDate check '{c}': {d.min():%d-%b-%Y} to {d.max():%d-%b-%Y}  "
                  f"({int(d.isna().sum())} unreadable)   <- is this the month you expect?")
    print("\nFirst 3 rows:")
    print(df.head(3).to_string(index=False))


# ----------------------------------------------------------------------------
# Loading into SQL Server
# ----------------------------------------------------------------------------
def load(df, table, server, database):
    try:
        import pyodbc
    except ImportError:
        sys.exit("ERROR: pyodbc is not installed. Run:  pip install pyodbc")

    try:
        conn = pyodbc.connect(conn_str(server, database), timeout=10)
    except Exception as e:
        sys.exit(f"ERROR: could not connect to SQL Server '{server}', database '{database}': {str(e)[:300]}\n"
                 f"Check the server name shown at the top of SSMS and pass it with --server "
                 f"(for example --server \"MYPC\\SQLEXPRESS\").")
    cur = conn.cursor()
    srv, db = cur.execute("SELECT @@SERVERNAME, DB_NAME()").fetchone()
    print(f"\nConnected to SQL Server '{srv}', database '{db}'.")
    print("   (In SSMS, run  SELECT @@SERVERNAME, DB_NAME();  - it must show the same two names.)")

    exists = cur.execute("SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES "
                         "WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = ?", table).fetchone()[0]
    if exists:
        old = cur.execute(f"SELECT COUNT(*) FROM [dbo].[{table}]").fetchone()[0]
        print(f"\n'dbo.{table}' already exists with {old} rows. It will be REPLACED with {len(df)} rows from Excel.")
    else:
        print(f"\n'dbo.{table}' does not exist yet. It will be created with {len(df)} rows.")
    if input("Type YES to continue: ").strip() != "YES":
        sys.exit("Cancelled. Nothing was changed.")

    cols = [c for c in df.columns if c != "source_row"]
    col_sql = ", ".join(f"[{c}] NVARCHAR(500) NULL" for c in cols)
    try:
        cur.execute(f"DROP TABLE IF EXISTS [dbo].[{table}]")
        cur.execute(f"CREATE TABLE [dbo].[{table}] (source_row INT NOT NULL, {col_sql})")
        insert = (f"INSERT INTO [dbo].[{table}] (source_row, {', '.join(f'[{c}]' for c in cols)}) "
                  f"VALUES ({', '.join('?' * (len(cols) + 1))})")
        rows = [[int(r["source_row"])] + [None if pd.isna(r[c]) or r[c] == "" else str(r[c]) for c in cols]
                for _, r in df.iterrows()]
        cur.fast_executemany = True
        cur.executemany(insert, rows)
        loaded = cur.execute(f"SELECT COUNT(*) FROM [dbo].[{table}]").fetchone()[0]
        if loaded != len(df):
            conn.rollback()
            sys.exit(f"ERROR: Excel had {len(df)} rows but SQL has {loaded}. Rolled back - nothing changed.")
        conn.commit()
        # proof: read the column names back from SQL Server itself
        names = [r[0] for r in cur.execute(
            "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS "
            "WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = ? ORDER BY ORDINAL_POSITION", table).fetchall()]
    except Exception as e:
        conn.rollback()
        sys.exit(f"ERROR while loading (rolled back, nothing changed): {str(e)[:400]}")
    finally:
        conn.close()

    print(f"\nDONE. {loaded} rows are now in [{srv}].[{db}].[dbo].[{table}]")
    print("Columns in SQL Server now: " + ", ".join(names))
    if "source_row" not in names:
        print("WARNING: source_row is missing - something unexpected happened. Send me this screen.")


def main():
    ap = argparse.ArgumentParser(description="Load the Fetched tab into SQL Server (safe by default).")
    ap.add_argument("--file", default="Recheck.xlsx")
    ap.add_argument("--sheet", default="Fetched")
    ap.add_argument("--table", default="raw_fetched")
    ap.add_argument("--month", help="keep only this month, e.g. 2026-09, or a range 2026-08:2026-09 (needs --date-col)")
    ap.add_argument("--date-col", help="SQL-style name of the date column, e.g. date")
    ap.add_argument("--server", default="localhost", help="SQL Server name as shown in SSMS (default: localhost)")
    ap.add_argument("--database", default="logsheet_analysis")
    ap.add_argument("--load", action="store_true", help="really load into SQL Server (default is a read-only preview)")
    a = ap.parse_args()

    path = find_file(a.file)
    print(f"Reading: {path}")
    df, mapping = read_fetched(path, a.sheet)
    if a.month:
        if not a.date_col:
            sys.exit("ERROR: --month needs --date-col (the name of your date column as shown in the preview).")
        df = filter_month(df, a.date_col, a.month)
    report(df, mapping, a.table)

    if not a.load:
        print("\nPREVIEW ONLY - nothing was changed. If this looks right, run again with --load")
        return
    load(df, a.table, a.server, a.database)


if __name__ == "__main__":
    main()