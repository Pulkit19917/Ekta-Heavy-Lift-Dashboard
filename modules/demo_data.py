"""demo_data.py - lets the online (Streamlit Cloud) copy run without SQL Server.

On your Windows PC the dashboard keeps using SQL Server.
On Streamlit Cloud (Linux) it reads the CSV files in <project>/demo_data instead.
"""
import sys
from pathlib import Path

import pandas as pd

DEMO_DIR = Path(__file__).resolve().parent.parent / "demo_data"


def use_demo() -> bool:
    return not sys.platform.startswith("win") and DEMO_DIR.is_dir()


def read(view_name: str) -> pd.DataFrame:
    path = DEMO_DIR / (view_name.split(".")[-1] + ".csv")      # dbo.vw_x -> vw_x.csv
    df = pd.read_csv(path)
    for col in ("Month Start", "Date"):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col])
    return df
