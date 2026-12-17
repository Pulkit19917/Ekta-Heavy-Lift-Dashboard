"""
copy_logsheets.py

Walks through a source folder (and ALL its subfolders), finds the workbooks
whose names are in WANTED_FILES, and copies them into ONE folder: "Logsheet2".

- Match is on the file NAME (without extension), ignoring capitals and extra
  spaces. It is an EXACT match, so "MUNDRA - 26" will not pick up
  "MUNDRA - 26-EXIM" (that one is listed separately).
- Extensions searched: .xlsx  .xlsm  .xls  (change EXTENSIONS below)
- If the same name exists in more than one subfolder, the one in the
  shallowest folder is copied (ties -> most recently modified), and a
  warning lists the others.
- Files in the destination are overwritten by a fresh copy.
- Source files are only read, never changed or moved.

USAGE: python copy_logsheets.py   (no extra packages needed)
"""

import os
import re
import shutil

# ============================== CONFIG ==============================
import config   # folders are set in config.py (or with the EKTA_LOGSHEET_SOURCE variable)

SOURCE_FOLDER = str(config.LOGSHEET_SOURCE_DIR)   # where the site logsheets are kept
DEST_FOLDER = str(config.LOGSHEET_DIR)            # created if it doesn't exist
EXTENSIONS = (".xlsx", ".xlsm", ".xls")

WANTED_FILES = [
    "Ahmedabaad-26",
    "Aanand- 26",
    "BMCT-2026",
    "Ennore-2026",
    "Karjan-LnT",
    "Kattupalli-2025-26",
    "MUNDRA - 26",
    "MUNDRA - 26-EXIM",
    "SURAT-50 TON Crane",
    "TALOJA-25-26",
    "SANY 8 RnD-2026",
    "MAHARASHTRA-26",
    "HAZIRA-26",
    "Arakkonam-26",
    "Cuttak-2025-26",
    "Hind Terminal-25-26",
    "KHEMLI-25",
    "KISHANGARH-25-26",
    "KOTA-25-26",
    "MALANPUR GWALIOR-26",
    "MALUR-26",
    "Mandalgarh-2025",
    "MIRAJ-26",
    "MLPM-26",
    "Nagpur-26",
    "NATHDWARA-25-26",
    "Rachagunneri RST - 2026",
    "SARADHANA-MAY26",
    "SATNA & PALI-25-26",
    "Sical-2026",
    "Trailer",
    "Vadodara-26",
    "Tumb-2026",
    "NAVSARI-26",
    "NEEMUCH-26",

]
# ======================================================================


def normalize(text):
    return re.sub(r"\s+", " ", str(text).strip().lower())


def main():
    src = os.path.abspath(SOURCE_FOLDER)
    dest = os.path.abspath(DEST_FOLDER)

    if not os.path.isdir(src):
        print(f"ERROR: source folder not found: {src}")
        return

    os.makedirs(dest, exist_ok=True)
    wanted = {normalize(n): n for n in WANTED_FILES}

    # ---- find all matching files ----
    found = {}   # normalized name -> [paths]
    for root, dirs, files in os.walk(src):
        # don't look inside the destination if it sits under the source
        dirs[:] = [d for d in dirs if os.path.abspath(os.path.join(root, d)) != dest]
        for fn in files:
            if fn.startswith("~$") or not fn.lower().endswith(EXTENSIONS):
                continue
            key = normalize(os.path.splitext(fn)[0])
            if key in wanted:
                found.setdefault(key, []).append(os.path.join(root, fn))

    # ---- copy ----
    copied, failed = [], []
    for key, original in wanted.items():
        paths = found.get(key)
        if not paths:
            continue
        paths.sort(key=lambda p: (p.count(os.sep), -os.path.getmtime(p)))
        chosen = paths[0]
        if len(paths) > 1:
            print(f"WARNING: {len(paths)} files named '{original}'. Copying: {chosen}")
            for other in paths[1:]:
                print(f"           Ignored: {other}")
        try:
            shutil.copy2(chosen, os.path.join(dest, os.path.basename(chosen)))
            copied.append(original)
            print(f"[+] {original:<28} <- {chosen}")
        except Exception as e:
            failed.append((original, f"{type(e).__name__}: {e}"))
            print(f"[x] {original:<28} FAILED: {e}")

    missing = [n for k, n in wanted.items() if k not in found]

    # ---- report ----
    print("\n" + "=" * 60)
    print(f"  Copied : {len(copied)} of {len(wanted)}   ->  {dest}")
    if failed:
        print(f"  Failed : {len(failed)} (file open in Excel or no permission?)")
        for n, why in failed:
            print(f"      - {n}: {why}")
    if missing:
        print(f"  Not found : {len(missing)}")
        for n in missing:
            print(f"      - {n}")
    print("=" * 60)


if __name__ == "__main__":
    main()