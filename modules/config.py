"""config.py - the ONE place where folders and database settings are defined.

Every script imports its paths from here, so nothing is typed into the code and the
project runs from any folder or PC.  The layout it expects (all inside the project folder):

    <project>/
        modules/        the Python scripts (this file lives here)
        Worksheets/     working Excel files: Recheck.xlsx, Avg_Dsl.xlsx, PO_Register.xlsx,
                        asset_register.xlsx, SES_Credential.xlsx (never uploaded to GitHub)
        Logsheet2/      working copies of the site logsheets (filled by copy_logsheet.py)
        json/           small cache / setting files written by the dashboard
        sql/            the SQL scripts that build the tables and views

Folders that live OUTSIDE the project can be pointed to with an environment variable
(no code change).  In a command window, before starting the dashboard:

    set EKTA_LOGSHEET_SOURCE=D:\\Shared Folder\\Logsheet-All Site
    set EKTA_SQL_SERVER=MYPC\\SQLEXPRESS

Run  python config.py  to print every path and check that it exists.
"""
import os
from pathlib import Path

MODULES_DIR = Path(__file__).resolve().parent
PROJECT_DIR = MODULES_DIR.parent


def _folder(env_name: str, default: Path) -> Path:
    """Use the environment variable when it is set, otherwise the default folder."""
    return Path(os.environ.get(env_name) or default)


# ---- Folders ---------------------------------------------------------------------------
WORKSHEETS_DIR = _folder("EKTA_WORKSHEETS_DIR", PROJECT_DIR / "Worksheets")
LOGSHEET_DIR = _folder("EKTA_LOGSHEET_DIR", PROJECT_DIR / "Logsheet2")                  # working copies
LOGSHEET_SOURCE_DIR = _folder("EKTA_LOGSHEET_SOURCE", PROJECT_DIR / "Logsheet-All Site")  # the live originals
JSON_DIR = _folder("EKTA_JSON_DIR", PROJECT_DIR / "json")
WA_FOLDER = _folder("EKTA_WA_FOLDER", PROJECT_DIR)      # holds the WhatsApp photos (output/) and site_names.json
OUTPUT_DIR = WA_FOLDER / "output"
ANALYSIS_DB = PROJECT_DIR / "Analysis" / "analysis.db"   # small SQLite file used only by check_hmr.py

# ---- Files -----------------------------------------------------------------------------
RECHECK_FILE = WORKSHEETS_DIR / "Recheck.xlsx"
AVG_DIESEL_FILE = WORKSHEETS_DIR / "Avg_Dsl.xlsx"

# ---- SQL Server ------------------------------------------------------------------------
SQL_DRIVER = os.environ.get("EKTA_SQL_DRIVER", "ODBC Driver 17 for SQL Server")
SQL_SERVER = os.environ.get("EKTA_SQL_SERVER", "localhost")
SQL_DATABASE = os.environ.get("EKTA_SQL_DATABASE", "logsheet_analysis")
SQL_CONN_STR = (
    f"DRIVER={{{SQL_DRIVER}}};"
    f"SERVER={SQL_SERVER};"
    f"DATABASE={SQL_DATABASE};"
    "Trusted_Connection=yes;"          # Windows login, same as SSMS
    "TrustServerCertificate=yes;"
)

# Folders the dashboard WRITES into must exist on a fresh download (they are not uploaded to GitHub).
for _folder_to_make in (WORKSHEETS_DIR, JSON_DIR):
    try:
        _folder_to_make.mkdir(parents=True, exist_ok=True)
    except OSError:
        pass


if __name__ == "__main__":
    for _name in ("PROJECT_DIR", "WORKSHEETS_DIR", "LOGSHEET_DIR", "LOGSHEET_SOURCE_DIR", "JSON_DIR",
                  "WA_FOLDER", "OUTPUT_DIR", "RECHECK_FILE", "AVG_DIESEL_FILE"):
        _p = globals()[_name]
        print(f"{_name:<22} {'OK     ' if _p.exists() else 'missing'}  {_p}")
    print(f"{'SQL server / database':<22}          {SQL_SERVER} / {SQL_DATABASE}")
