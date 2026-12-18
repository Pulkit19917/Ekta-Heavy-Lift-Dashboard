"""
fetch_recheck.py  (v6 - Opening HMR + Container End Count + HMR at Diesel Fill)

Reverse of push_tab_a.py. Pulls data from site logsheets into one sheet.

NEW IN v6:
  * Adds "HMR at Diesel Fill" to the fetched output, even if the template
    does not contain this column.
  * "Container End Count" continues to be fetched automatically.
  * Both extra fields are included in Fetched and Table.
  * All existing Opening HMR, merged-cell, and Date slicer logic is retained.

IMPORTANT:
  The source logsheet must contain a matching "HMR at Diesel Fill" header.
  If a site uses a different header name, add it to FIELD_ALIASES below.
"""

import io
import os
import re
import time
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    from colorama import init as colorama_init, Fore, Style
    colorama_init()
except ImportError:
    class _NoColor:
        def __getattr__(self, name):
            return ""
    Fore = Style = _NoColor()


# ============================== CONFIG ==============================

import config   # project folders (config.py)

# Same Recheck.xlsx that "Run ALL" and load_fetched.py use: the one in the project's main
# folder if there is one, otherwise Worksheets/Recheck.xlsx.
_ROOT_RECHECK = config.PROJECT_DIR / "Recheck.xlsx"
RECHECK_FILE = str(_ROOT_RECHECK if _ROOT_RECHECK.is_file() else config.RECHECK_FILE)
TEMPLATE_SHEET = None
OUTPUT_SHEET = "Fetched"
TABLE_SHEET = "Table"
TABLE_NAME = "FetchedTable"

INCLUDE_SKIPPED_IN_TABLE = False

LOGSHEET_FOLDERS = [str(config.LOGSHEET_DIR)]   # where copy_logsheet.py puts its copies

HEADER_ROW = 1
STATUS_HEADER = "Fetch Status"
END_DATE = None
SKIP_EMPTY_ROWS = True

# v6: fields fetched even when absent from the template headers.
EXTRA_FIELDS = [
    "Container End Count",
    "HMR at Diesel Fill",
]

OPENING_HEADER = "Opening HMR"
OPENING_SOURCE_HEADER = "Opening HMR Source"
ADD_OPENING_SOURCE_COLUMN = True

# Alternative names used by different site logsheets.
FIELD_ALIASES = {
    "starting hmr": ["opening hmr", "start hmr"],
    "closing hmr": ["end hmr"],
    "hmr at diesel fill": [
        "hmr at diesel filling",
        "hmr during diesel fill",
        "hmr at time of diesel fill",
        "hmr during diesel filling",
    ],
    "container end count": [
        "container ending count",
        "end container count",
    ],
}

MAX_HEADER_SEARCH_ROWS = 25
MAX_SCAN_ROWS = 400
MAX_NO_DATE_STREAK = 10
MAX_BLOCK_WIDTH = 20
MAX_LEFT_SCAN = 6
MAX_EMPTY_STREAK = 200

# ====================================================================

KEY_HEADERS = {
    "date",
    "source file name",
    "uid",
    "block start column",
    "shift",
}
BLANK_MARKERS = {"-", "--", "—", "–", "n/a", "na"}
_T0 = time.time()


def log(msg):
    print(
        f"{Fore.CYAN}[{time.time() - _T0:6.1f}s]"
        f"{Style.RESET_ALL} {msg}",
        flush=True,
    )


def normalize(text):
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text).strip().lower())


def is_blank(value):
    return value is None or normalize(value) in BLANK_MARKERS


def as_number(value):
    """Convert a cell value to a number, or return None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    if is_blank(value):
        return None
    try:
        return float(str(value).strip().replace(",", ""))
    except (ValueError, TypeError):
        return None


def col_for(header_map, name):
    """Find a field column using its standard name or an alias."""
    col = header_map.get(name)
    if col is not None:
        return col

    for alternative in FIELD_ALIASES.get(name, []):
        col = header_map.get(normalize(alternative))
        if col is not None:
            return col

    return None


def read_file_bytes(path):
    started = time.time()
    with open(path, "rb") as file:
        data = file.read()
    log(
        f"  read {os.path.basename(path)} "
        f"({len(data) / 1e6:.1f} MB in {time.time() - started:.1f}s)"
    )
    return data


def save_with_retry(workbook, filepath):
    while True:
        try:
            workbook.save(filepath)
            return
        except PermissionError:
            print(
                f"\n{Fore.YELLOW}Can't save - "
                f"'{os.path.basename(filepath)}' is open in Excel."
                f"{Style.RESET_ALL}"
            )
            input("  Close it, then press Enter to try again... ")


def normalize_date(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if hasattr(value, "year") and hasattr(value, "month"):
        return value

    text = str(value).strip()
    formats = (
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%Y-%m-%d",
        "%m/%d/%Y",
        "%d/%m/%y",
        "%d-%m-%y",
    )
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_user_date(text):
    """Accept DD/MM, DD/MM/YYYY, or DD/MM/YY."""
    text = text.strip().replace("-", "/").replace(".", "/")

    for fmt in ("%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    try:
        return datetime.strptime(text, "%d/%m").replace(
            year=datetime.now().year
        ).date()
    except ValueError:
        return None


def prompt_start_date():
    while True:
        text = input(
            "\nFrom which date do you want the data? "
            "(DD/MM or DD/MM/YYYY): "
        )
        date_value = parse_user_date(text)
        if date_value:
            return date_value
        print(
            f"{Fore.RED}Couldn't read '{text}'. "
            f"Try e.g. 18/08 or 18/08/2026.{Style.RESET_ALL}"
        )


# ---------------------- locating things in a site file ----------------------

_MONTHS = {
    month: number
    for number, month in enumerate(
        [
            "jan", "feb", "mar", "apr", "may", "jun",
            "jul", "aug", "sep", "oct", "nov", "dec",
        ],
        start=1,
    )
}

_TAB_RE = re.compile(
    r"^\s*([A-Za-z]{3,9})[\s\-_./]*(\d{4}|\d{2})(?!\d)"
)


def month_of_sheet(name):
    match = _TAB_RE.match(name)
    if not match:
        return None

    month = _MONTHS.get(match.group(1)[:3].lower())
    if month is None:
        return None

    year = int(match.group(2))
    if year < 100:
        year += 2000

    return year, month


def _prefer_updated(tabs):
    updated = [tab for tab in tabs if "updated" in tab.lower()]
    return (updated or tabs)[0]


def sheets_to_scan(workbook, start_date):
    """
    Return (tabs_to_scan, error, lookback_tab).
    """
    if len(workbook.sheetnames) == 1:
        return [workbook.sheetnames[0]], None, None

    start_ym = (start_date.year, start_date.month)
    end_ym = (END_DATE.year, END_DATE.month) if END_DATE else None
    by_month, earlier = {}, {}

    for sheet_name in workbook.sheetnames:
        year_month = month_of_sheet(sheet_name)
        if year_month is None:
            continue

        if year_month >= start_ym and (
            end_ym is None or year_month <= end_ym
        ):
            by_month.setdefault(year_month, []).append(sheet_name)
        elif year_month < start_ym:
            earlier.setdefault(year_month, []).append(sheet_name)

    if not by_month:
        return (
            [],
            f"no month tab from {start_date.strftime('%b-%y')} "
            f"onward in {workbook.sheetnames}",
            None,
        )

    chosen = [
        _prefer_updated(by_month[year_month])
        for year_month in sorted(by_month)
    ]

    lookback = (
        _prefer_updated(earlier[max(earlier)])
        if earlier
        else None
    )

    return chosen, None, lookback


def find_block_header_row(worksheet, start_col_letter):
    col_index = column_index_from_string(start_col_letter)

    for row in range(1, MAX_HEADER_SEARCH_ROWS + 1):
        if normalize(
            worksheet.cell(row=row, column=col_index).value
        ) == "date":
            return row

    return None


def find_block_header_map(worksheet, start_col_letter, header_row):
    start_index = column_index_from_string(start_col_letter)
    header_map = {}

    for offset in range(MAX_BLOCK_WIDTH):
        col = start_index + offset
        value = worksheet.cell(row=header_row, column=col).value

        if value is None or str(value).strip() == "":
            break

        header_map.setdefault(normalize(value), col)

    for offset in range(1, MAX_LEFT_SCAN + 1):
        col = start_index - offset
        if col < 1:
            break

        value = worksheet.cell(row=header_row, column=col).value
        if value is None or str(value).strip() == "":
            break

        header_map.setdefault(normalize(value), col)

    return header_map


def build_merged_lookup(worksheet):
    """Map non-anchor merged cells to their merge anchor and top row."""
    lookup = {}

    for cell_range in worksheet.merged_cells.ranges:
        anchor = worksheet.cell(
            row=cell_range.min_row,
            column=cell_range.min_col,
        )

        for row in range(cell_range.min_row, cell_range.max_row + 1):
            for col in range(cell_range.min_col, cell_range.max_col + 1):
                if (row, col) != (
                    cell_range.min_row,
                    cell_range.min_col,
                ):
                    lookup[(row, col)] = (anchor, cell_range.min_row)

    return lookup


def build_file_index(folders):
    started = time.time()
    index = {}
    count = 0

    for folder in folders:
        for current_root, _dirs, filenames in os.walk(
            os.path.abspath(folder)
        ):
            for filename in filenames:
                lower_name = filename.lower()

                if not lower_name.endswith((".xlsx", ".xlsm")):
                    continue
                if lower_name.startswith("~$"):
                    continue

                stem = os.path.splitext(lower_name)[0]
                index.setdefault(stem, []).append(
                    os.path.join(current_root, filename)
                )
                count += 1

    for paths in index.values():
        paths.sort(
            key=lambda path: (
                path.lower().count(os.sep),
                path.lower(),
            )
        )

    log(
        f"  indexed {count} workbook(s) "
        f"in {time.time() - started:.1f}s"
    )
    return index


_warned = set()


def find_source_file(source_name, index):
    raw = str(source_name).strip().strip('"').replace("/", os.sep)
    stem = os.path.splitext(os.path.basename(raw).lower())[0]
    matches = index.get(stem, [])

    if not matches:
        return None

    if len(matches) > 1 and stem not in _warned:
        _warned.add(stem)
        print(
            f"{Fore.YELLOW}WARNING: multiple files for "
            f"'{source_name}'. Using: {matches[0]}{Style.RESET_ALL}"
        )
        for match in matches[1:]:
            print(f"          Other match: {match}")

    return matches[0]


def scan_block(worksheet, merged, block, start_date, field_names):
    """
    Scan a block once and return (records, error, prior).

    Each record includes values for fields that exist in the source
    header map, including HMR at Diesel Fill.
    """
    header_row = find_block_header_row(worksheet, block)
    if header_row is None:
        return (
            None,
            f"no 'Date' header in column {block} of '{worksheet.title}'",
            None,
        )

    header_map = find_block_header_map(worksheet, block, header_row)
    date_col = column_index_from_string(block)
    shift_col = header_map.get("shift")
    start_col = col_for(header_map, "starting hmr")
    close_col = col_for(header_map, "closing hmr")

    records = []
    seen_date = False
    no_date_streak = 0
    prior = None
    last_date, slot = None, 0

    for row in range(
        header_row + 1,
        header_row + 1 + MAX_SCAN_ROWS,
    ):
        # A DATE cell merged over both shifts holds its value only in the top cell.
        date_cell = (
            merged[(row, date_col)][0]
            if (row, date_col) in merged
            else worksheet.cell(row=row, column=date_col)
        )
        date_value = normalize_date(date_cell.value)

        if date_value is None:
            if seen_date:
                no_date_streak += 1
                if no_date_streak >= MAX_NO_DATE_STREAK:
                    break
            continue

        seen_date = True
        no_date_streak = 0

        # 0 = first row of this date (first shift), 1 = second row.
        slot = slot + 1 if date_value == last_date else 0
        last_date = date_value

        if date_value < start_date:
            if close_col:
                closing_value = as_number(
                    worksheet.cell(row=row, column=close_col).value
                )
                if closing_value is not None:
                    prior = (closing_value, date_value)
            continue

        if END_DATE and date_value > END_DATE:
            continue

        shift_value = (
            worksheet.cell(row=row, column=shift_col).value
            if shift_col
            else None
        )

        values = {}
        any_value = False

        for field_name in field_names:
            source_col = col_for(header_map, field_name)
            if source_col is None:
                continue

            cell = worksheet.cell(row=row, column=source_col)

            if (row, source_col) in merged:
                anchor, top_row = merged[(row, source_col)]

                # Don't repeat vertically merged values on lower rows.
                if row != top_row:
                    continue

                cell = anchor

            if is_blank(cell.value):
                continue

            values[field_name] = (cell.value, cell.number_format)
            any_value = True

        if SKIP_EMPTY_ROWS and not any_value:
            continue

        start_raw = (
            as_number(worksheet.cell(row=row, column=start_col).value)
            if start_col
            else None
        )
        close_raw = (
            as_number(worksheet.cell(row=row, column=close_col).value)
            if close_col
            else None
        )

        records.append(
            {
                "date": date_value,
                "shift": shift_value,
                "slot": slot,
                "values": values,
                "has_shift_col": bool(shift_col),
                "start_raw": start_raw,
                "close_raw": close_raw,
                "missing": [
                    name
                    for name in field_names
                    if col_for(header_map, name) is None
                ],
            }
        )

    return records, None, prior


def last_closing_in_block(worksheet, block):
    """Get the last closing HMR from a previous month tab."""
    header_row = find_block_header_row(worksheet, block)
    if header_row is None:
        return None

    header_map = find_block_header_map(worksheet, block, header_row)
    close_col = col_for(header_map, "closing hmr")
    if close_col is None:
        return None

    date_col = column_index_from_string(block)
    merged = build_merged_lookup(worksheet)
    last = None
    seen_date = False
    streak = 0

    for row in range(
        header_row + 1,
        header_row + 1 + MAX_SCAN_ROWS,
    ):
        date_cell = (
            merged[(row, date_col)][0]
            if (row, date_col) in merged
            else worksheet.cell(row=row, column=date_col)
        )
        date_value = normalize_date(date_cell.value)

        if date_value is None:
            if seen_date:
                streak += 1
                if streak >= MAX_NO_DATE_STREAK:
                    break
            continue

        seen_date = True
        streak = 0

        closing_value = as_number(
            worksheet.cell(row=row, column=close_col).value
        )
        if closing_value is not None:
            last = (closing_value, date_value)

    return last


def build_sequence(
    source_workbook,
    path,
    sheet_list,
    lookback,
    block,
    start_date,
    field_names,
    merged_cache,
    block_cache,
):
    """Collect records for one block and resolve Opening HMR."""
    sequence = []
    first_error = None
    seed = None
    first_ok_tab = True

    for sheet_name in sheet_list:
        cache_key = (path, sheet_name, block)

        if cache_key not in block_cache:
            source_sheet = source_workbook[sheet_name]

            if (path, sheet_name) not in merged_cache:
                merged_cache[(path, sheet_name)] = build_merged_lookup(
                    source_sheet
                )

            block_cache[cache_key] = scan_block(
                source_sheet,
                merged_cache[(path, sheet_name)],
                block,
                start_date,
                field_names,
            )

        records, error, prior = block_cache[cache_key]

        if error:
            first_error = first_error or error
            continue

        if first_ok_tab:
            seed = prior
            first_ok_tab = False

        for record in records:
            record = dict(record)
            record["sheet"] = sheet_name
            sequence.append(record)

    if seed is None and lookback:
        seed = last_closing_in_block(
            source_workbook[lookback],
            block,
        )

    last_close = seed[0] if seed else None
    from_before_start = seed is not None

    for record in sequence:
        if record["start_raw"] is not None:
            record["opening"] = record["start_raw"]
            record["opening_source"] = "Recorded"
        elif last_close is not None:
            record["opening"] = last_close
            record["opening_source"] = (
                "Previous closing (before start date)"
                if from_before_start
                else "Previous closing"
            )
        else:
            record["opening"] = None
            record["opening_source"] = "Not found"

        if record["close_raw"] is not None:
            last_close = record["close_raw"]
            from_before_start = False

    return sequence, first_error


# ---------------------- Table tab + Date slicer ----------------------

def build_table_sheet(workbook, source_sheet):
    """Copy Fetched to Table and create a real Excel Table."""
    if TABLE_SHEET in workbook.sheetnames:
        del workbook[TABLE_SHEET]

    table_sheet = workbook.create_sheet(TABLE_SHEET)
    ncols = source_sheet.max_column
    date_col = None
    date_header = None

    for col in range(1, ncols + 1):
        if normalize(source_sheet.cell(row=1, column=col).value) == "date":
            date_col = col
            date_header = str(source_sheet.cell(row=1, column=col).value)
            break

    output_row = 0
    widths = {}

    for row in range(1, source_sheet.max_row + 1):
        if (
            row > 1
            and date_col
            and not INCLUDE_SKIPPED_IN_TABLE
            and source_sheet.cell(row=row, column=date_col).value is None
        ):
            continue

        output_row += 1

        for col in range(1, ncols + 1):
            source_cell = source_sheet.cell(row=row, column=col)
            target_cell = table_sheet.cell(
                row=output_row,
                column=col,
                value=source_cell.value,
            )

            if (
                source_cell.number_format
                and source_cell.number_format != "General"
            ):
                target_cell.number_format = source_cell.number_format

            length = (
                len(str(source_cell.value)) + 2
                if source_cell.value is not None
                else 8
            )
            widths[col] = max(
                widths.get(col, 8),
                min(length, 40),
            )

    if output_row < 2:
        del workbook[TABLE_SHEET]
        return None

    for col, width in widths.items():
        table_sheet.column_dimensions[
            get_column_letter(col)
        ].width = width

    table = Table(
        displayName=TABLE_NAME,
        ref=f"A1:{get_column_letter(ncols)}{output_row}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showRowStripes=True,
    )
    table_sheet.add_table(table)
    table_sheet.freeze_panes = "A2"

    return ncols, output_row, date_header


def add_date_slicer(path, ncols, date_header):
    """Add a Date slicer using desktop Excel on Windows."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print(
            f"  {Fore.YELLOW}Slicer skipped: "
            f"run 'pip install pywin32' to enable it.{Style.RESET_ALL}"
        )
        return

    if not date_header:
        print(
            f"  {Fore.YELLOW}Slicer skipped: "
            f"no 'Date' column found.{Style.RESET_ALL}"
        )
        return

    excel = None

    try:
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        workbook = excel.Workbooks.Open(os.path.abspath(path))
        worksheet = workbook.Worksheets(TABLE_SHEET)
        list_object = worksheet.ListObjects(TABLE_NAME)

        slicer_cache = workbook.SlicerCaches.Add2(
            list_object,
            date_header,
        )
        slicer_cache.Slicers.Add(
            worksheet,
            pythoncom.Empty,
            "DateSlicer",
            "Date",
            worksheet.Cells(1, 1).Top,
            worksheet.Cells(1, ncols + 2).Left,
            170,
            320,
        )

        workbook.Save()
        workbook.Close(False)
        print(
            f"  {Fore.GREEN}Date slicer added on "
            f"'{TABLE_SHEET}'.{Style.RESET_ALL}"
        )

    except Exception as error:
        print(
            f"  {Fore.YELLOW}Slicer could not be added "
            f"({type(error).__name__}: {error}). "
            f"The table itself is fine.{Style.RESET_ALL}"
        )

    finally:
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


# ------------------------------- main -------------------------------

def main():
    print("=" * 64)
    print("  fetch_recheck.py - pull site logsheet data from a start date")
    print("=" * 64)

    start_date = prompt_start_date()

    print(
        f"Fetching from {start_date.strftime('%d/%m/%Y')} "
        f"till the last entered date"
        f"{' (end ' + END_DATE.strftime('%d/%m/%Y') + ')' if END_DATE else ''}.\n"
    )

    log(f"Opening {os.path.basename(RECHECK_FILE)} ...")
    keep_vba = RECHECK_FILE.lower().endswith(".xlsm")

    workbook = load_workbook(
        io.BytesIO(read_file_bytes(RECHECK_FILE)),
        keep_vba=keep_vba,
    )

    template_sheet = (
        workbook[TEMPLATE_SHEET]
        if TEMPLATE_SHEET
        else workbook[workbook.sheetnames[0]]
    )
    template_name = template_sheet.title

    # Read template layout.
    key_cols = {}
    field_cols = {}
    output_headers = []

    for col in range(1, template_sheet.max_column + 1):
        value = template_sheet.cell(row=HEADER_ROW, column=col).value

        if value is None or str(value).strip() == "":
            continue

        normalized = normalize(value)

        if normalized == normalize(STATUS_HEADER):
            continue

        output_headers.append((str(value).strip(), normalized))

        if normalized in KEY_HEADERS:
            key_cols[normalized] = col
        else:
            field_cols[normalized] = str(value).strip()

    missing = [
        key
        for key in ("source file name", "block start column")
        if key not in key_cols
    ]

    if missing:
        print(
            f"\nERROR: template sheet '{template_name}' "
            f"is missing header(s): {missing}"
        )
        raise SystemExit(1)

    # Insert computed Opening HMR columns.
    opening_n = normalize(OPENING_HEADER)
    opening_src_n = normalize(OPENING_SOURCE_HEADER)

    field_cols.pop(opening_n, None)
    field_cols.pop(opening_src_n, None)

    output_headers = [
        (header, normalized)
        for header, normalized in output_headers
        if normalized not in (opening_n, opening_src_n)
    ]

    insert_at = len(output_headers)

    for index, (_header, normalized) in enumerate(output_headers):
        if normalized == "starting hmr":
            insert_at = index + 1
            break

    new_columns = [(OPENING_HEADER, opening_n)]

    if ADD_OPENING_SOURCE_COLUMN:
        new_columns.append((OPENING_SOURCE_HEADER, opening_src_n))

    output_headers[insert_at:insert_at] = new_columns

    # Add both extra fields if they are not already in the template.
    for extra in EXTRA_FIELDS:
        normalized = normalize(extra)

        if normalized and normalized not in field_cols and normalized not in KEY_HEADERS:
            field_cols[normalized] = extra
            output_headers.append((extra, normalized))
            log(
                f"'{extra}' is not in the template - "
                "it will be fetched anyway."
            )

    log(f"Fields to fetch ({len(field_cols)}): {list(field_cols.values())}")
    field_names = list(field_cols.keys())

    source_col = key_cols["source file name"]
    block_col = key_cols["block start column"]
    uid_col = key_cols.get("uid")
    shift_col = key_cols.get("shift")

    # Read template rows.
    template_rows = []
    empty_streak = 0

    for row in range(HEADER_ROW + 1, template_sheet.max_row + 1):
        source_name = template_sheet.cell(row=row, column=source_col).value

        if source_name is None or str(source_name).strip() == "":
            empty_streak += 1
            if empty_streak >= MAX_EMPTY_STREAK:
                break
            continue

        empty_streak = 0

        template_rows.append(
            {
                "idx": len(template_rows),
                "src": str(source_name).strip(),
                "uid": (
                    template_sheet.cell(row=row, column=uid_col).value
                    if uid_col
                    else ""
                ),
                "blk": template_sheet.cell(row=row, column=block_col).value,
                "shift": (
                    template_sheet.cell(row=row, column=shift_col).value
                    if shift_col
                    else None
                ),
            }
        )

    print(
        f"{len(template_rows)} template row(s) found "
        f"in '{template_name}'.\n"
    )

    log("Indexing logsheet folder(s) ...")
    file_index = build_file_index(LOGSHEET_FOLDERS)

    open_workbooks = {}
    open_errors = {}
    merged_cache = {}
    block_cache = {}
    sequence_cache = {}
    announced = set()

    output_records = []
    skipped_records = []
    per_file = {}
    no_shift_used = {}
    block_rows = {}                     # template rows per (file, block)
    for item in template_rows:
        key = (item["src"].lower(), str(item["blk"]).strip().upper())
        block_rows[key] = block_rows.get(key, 0) + 1
    missing_fields = {}
    opening_stats = {}

    log(f"Fetching for {len(template_rows)} template row(s) ...")

    for template in template_rows:
        uid = template["uid"]
        source_name = template["src"]
        file_stats = per_file.setdefault(source_name, [0, 0, 0])

        def fail(reason):
            file_stats[2] += 1
            skipped_records.append(
                {"t": template, "status": f"SKIPPED: {reason}"}
            )
            print(
                f"  {Fore.RED}[x] {str(uid):<32} -> "
                f"{source_name:<22} SKIPPED: {reason}{Style.RESET_ALL}"
            )

        if template["blk"] is None or str(template["blk"]).strip() == "":
            fail("missing Block Start Column")
            continue

        block = str(template["blk"]).strip().upper()
        path = find_source_file(source_name, file_index)

        if path is None:
            fail("file not found under logsheet folder(s)")
            continue

        if path not in open_workbooks:
            log(f"Opening {os.path.basename(path)} ...")

            try:
                open_workbooks[path] = load_workbook(
                    io.BytesIO(read_file_bytes(path)),
                    data_only=True,
                    keep_links=False,
                )
            except Exception as error:
                open_workbooks[path] = None
                open_errors[path] = f"{type(error).__name__}: {error}"

        source_workbook = open_workbooks[path]

        if source_workbook is None:
            fail(f"could not open ({open_errors[path]})")
            continue

        sheet_list, error, lookback = sheets_to_scan(
            source_workbook,
            start_date,
        )

        if error:
            fail(error)
            continue

        if (path, block) not in announced:
            announced.add((path, block))
            print(
                f"      tabs to scan in {os.path.basename(path)} "
                f"(block {block}): {', '.join(sheet_list)}"
            )

        sequence_key = (path, block)

        if sequence_key not in sequence_cache:
            sequence_cache[sequence_key] = build_sequence(
                source_workbook,
                path,
                sheet_list,
                lookback,
                block,
                start_date,
                field_names,
                merged_cache,
                block_cache,
            )

        sequence, first_error = sequence_cache[sequence_key]

        all_records = []

        for record in sequence:
            if (
                record["has_shift_col"]
                and not is_blank(template["shift"])
                and normalize(record["shift"]) != normalize(template["shift"])
            ):
                continue

            record = dict(record)

            if not record["has_shift_col"]:
                record["shift"] = template["shift"]

            all_records.append(record)

        if not all_records:
            fail(
                first_error
                or f"no rows on/after {start_date.strftime('%d/%m/%Y')} "
                f"with data for shift '{template['shift']}'"
            )
            continue

        # No Shift column: the 1st template row of a block takes the 1st row of
        # each date, the 2nd takes the 2nd row. A single template row takes all.
        if not all_records[0]["has_shift_col"]:
            key = (source_name.lower(), block)
            position = no_shift_used.get(key, 0)
            no_shift_used[key] = position + 1
            wanted = block_rows[key]

            if wanted > 1:
                all_records = [
                    record for record in all_records
                    if record["slot"] == position
                    or (position == wanted - 1 and record["slot"] > position)
                ]

            if not all_records:
                print(
                    f"  {Fore.YELLOW}[=] {str(uid):<32} -> "
                    f"{source_name:<22} no Shift column - "
                    f"no separate row for this shift{Style.RESET_ALL}"
                )
                continue

        for record in all_records:
            for missing_name in record["missing"]:
                missing_fields.setdefault(
                    field_cols[missing_name],
                    set(),
                ).add(str(uid))

            source_label = record["opening_source"]
            opening_stats[source_label] = opening_stats.get(source_label, 0) + 1

            output_records.append(
                {
                    "t": template,
                    "rec": record,
                    "status": f"OK ({record['sheet']})",
                }
            )

        file_stats[0] += len(all_records)
        file_stats[1] += 1

        first_date = all_records[0]["date"]
        last_date = all_records[-1]["date"]

        print(
            f"  {Fore.GREEN}[+] {str(uid):<32} -> "
            f"{source_name:<22} {len(all_records)} row(s)  "
            f"{first_date.strftime('%d/%m')} to "
            f"{last_date.strftime('%d/%m')}{Style.RESET_ALL}"
        )

    # Build Fetched output sheet.
    if OUTPUT_SHEET in workbook.sheetnames:
        del workbook[OUTPUT_SHEET]

    output_sheet = workbook.create_sheet(OUTPUT_SHEET)
    all_headers = [header for header, _normalized in output_headers]
    all_headers.append(STATUS_HEADER)

    for col, header in enumerate(all_headers, start=1):
        cell = output_sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)

    output_sheet.freeze_panes = "A2"

    output_records.sort(
        key=lambda item: (
            item["rec"]["date"],
            item["t"]["idx"],
        )
    )

    output_row = 2

    for item in output_records:
        template = item["t"]
        record = item["rec"]

        for col, (_header, normalized) in enumerate(output_headers, start=1):
            if normalized == "date":
                cell = output_sheet.cell(
                    row=output_row,
                    column=col,
                    value=datetime(
                        record["date"].year,
                        record["date"].month,
                        record["date"].day,
                    ),
                )
                cell.number_format = "dd/mm/yyyy"

            elif normalized == "source file name":
                output_sheet.cell(
                    row=output_row, column=col, value=template["src"]
                )

            elif normalized == "uid":
                output_sheet.cell(
                    row=output_row, column=col, value=template["uid"]
                )

            elif normalized == "block start column":
                output_sheet.cell(
                    row=output_row, column=col, value=template["blk"]
                )

            elif normalized == "shift":
                output_sheet.cell(
                    row=output_row, column=col, value=record["shift"]
                )

            elif normalized == opening_n:
                output_sheet.cell(
                    row=output_row, column=col, value=record["opening"]
                )

            elif normalized == opening_src_n:
                output_sheet.cell(
                    row=output_row,
                    column=col,
                    value=record["opening_source"],
                )

            elif normalized in record["values"]:
                value, number_format = record["values"][normalized]
                cell = output_sheet.cell(
                    row=output_row,
                    column=col,
                    value=value,
                )

                if number_format and number_format != "General":
                    cell.number_format = number_format

        output_sheet.cell(
            row=output_row,
            column=len(all_headers),
            value=item["status"],
        )
        output_row += 1

    # Add skipped template rows to Fetched for troubleshooting.
    for item in skipped_records:
        template = item["t"]

        for col, (_header, normalized) in enumerate(output_headers, start=1):
            if normalized == "source file name":
                output_sheet.cell(
                    row=output_row, column=col, value=template["src"]
                )
            elif normalized == "uid":
                output_sheet.cell(
                    row=output_row, column=col, value=template["uid"]
                )
            elif normalized == "block start column":
                output_sheet.cell(
                    row=output_row, column=col, value=template["blk"]
                )
            elif normalized == "shift":
                output_sheet.cell(
                    row=output_row, column=col, value=template["shift"]
                )

        output_sheet.cell(
            row=output_row,
            column=len(all_headers),
            value=item["status"],
        )
        output_row += 1

    # Build Table sheet from Fetched.
    table_info = build_table_sheet(workbook, output_sheet)

    log(
        f"Saving Recheck.xlsx (sheets "
        f"'{OUTPUT_SHEET}' + '{TABLE_SHEET}') ..."
    )
    save_with_retry(workbook, RECHECK_FILE)
    print(f"  Saved: {RECHECK_FILE}")

    if table_info:
        log("Adding Date slicer (needs Excel) ...")
        add_date_slicer(
            RECHECK_FILE,
            table_info[0],
            table_info[2],
        )
    else:
        print(
            f"  {Fore.YELLOW}No data rows - "
            f"Table tab not created.{Style.RESET_ALL}"
        )

    # Report.
    print("\n" + "=" * 64)
    print("  REPORT")
    print("=" * 64)
    print(f"  Start date: {start_date.strftime('%d/%m/%Y')}")
    print(
        f"  Data rows written: {len(output_records)}   "
        f"Template rows skipped: {len(skipped_records)}\n"
    )

    for name, (rows_count, ok_count, bad_count) in sorted(per_file.items()):
        if bad_count == 0:
            flag, color = "OK", Fore.GREEN
        elif ok_count == 0:
            flag, color = "NOT FETCHED", Fore.RED
        else:
            flag, color = "PARTIAL", Fore.YELLOW

        print(
            f"  {color}[{flag:<11}] {name:<24} "
            f"{rows_count} row(s), {bad_count} template row(s) skipped"
            f"{Style.RESET_ALL}"
        )

    if opening_stats:
        print("\n  OPENING HMR - where each value came from:")

        for source_label, count in sorted(
            opening_stats.items(),
            key=lambda item: -item[1],
        ):
            color = Fore.YELLOW if source_label == "Not found" else ""
            print(
                f"    {color}{source_label:<38} "
                f"{count} row(s){Style.RESET_ALL}"
            )

    if missing_fields:
        print(
            f"\n{Fore.YELLOW}"
            "FIELDS WITH NO MATCHING COLUMN IN SOME BLOCKS:"
            f"{Style.RESET_ALL}"
        )

        for field, uids in sorted(missing_fields.items()):
            print(
                f"    {Fore.YELLOW}- {field}: "
                f"{len(uids)} UID(s){Style.RESET_ALL}"
            )

    print("=" * 64)


if __name__ == "__main__":
    while True:
        main()

        if input("\nRun again? (Y/N): ").strip().lower() != "y":
            print("Exiting.")
            break