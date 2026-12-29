import csv
import shutil
import sys
from copy import copy
from datetime import datetime
from pathlib import Path
from tkinter import Tk, filedialog
from typing import Optional
from openpyxl import load_workbook
from openpyxl.styles import Font

# --- CONFIG ---
MASTER_FILE = Path("Master GP.xlsx")
MASTER_SHEET_NAME = "Router GP"   # Change to "Router GP-" if your real tab has a trailing hyphen
BACKUP_DIR = Path("backups")

TARGET_STATUS = "damo_approved"
MASTER_DATA_START_ROW = 3         # Row 1 = summary/counts, Row 2 = headers
DOWNLOAD_DATA_START_ROW = 2       # Row 1 = headers

DEFAULT_TYPE = "TYPE_D"
DEFAULT_QUANTITY = 1
STATE_MAP = {
    "uttar pradesh east": "UP(East)",
}


def normalize_text(val) -> str:
    """Trim whitespace, collapse internal spaces, and lowercase."""
    if val is None:
        return ""
    return " ".join(str(val).strip().lower().split())


def normalize_code(val) -> str:
    """Normalize GP LGD codes across int, float (e.g. 87766.0), and text formats."""
    if val is None or isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else str(val).strip()
    s = str(val).strip().replace(",", "")
    if s in {"", "-"}:
        return ""
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def clean_cell_value(val, is_numeric_code: bool = False):
    """Convert empty CSV strings to None and numeric LGD codes to int."""
    if val is None:
        return None
    if isinstance(val, str):
        stripped = val.strip()
        if stripped == "":
            return None
        if is_numeric_code:
            compact = stripped.replace(",", "")
            if compact.isdigit():
                return int(compact)
            if compact.endswith(".0") and compact[:-2].isdigit():
                return int(compact[:-2])
        return stripped
    return val


def format_state(val):
    """Standardize 'Uttar Pradesh East' to 'UP(East)'; keep other states as-is."""
    cleaned = clean_cell_value(val)
    if cleaned is None:
        return None
    return STATE_MAP.get(normalize_text(cleaned), cleaned)


def get_next_sl_no(ws, up_to_row: int, start_row: int) -> int:
    """Return the next integer serial number after the last numeric entry in Column A."""
    for r in range(up_to_row, start_row - 1, -1):
        val = ws.cell(row=r, column=1).value
        if val is None or isinstance(val, bool):
            continue
        if isinstance(val, (int, float)):
            return int(val) + 1
        s = str(val).strip()
        if s.isdigit():
            return int(s) + 1
    return 1


def apply_cell_style(ws, template_row: Optional[int], dst_cell, force_bold: bool = False) -> None:
    """Copy font, alignment, border, and number format from template_row (excluding fill)."""
    if template_row is not None:
        src = ws.cell(row=template_row, column=dst_cell.column)
        font = copy(src.font)
        if force_bold:
            font.bold = True
        dst_cell.font = font
        dst_cell.alignment = copy(src.alignment)
        dst_cell.border = copy(src.border)
        dst_cell.number_format = src.number_format
    elif force_bold:
        dst_cell.font = Font(bold=True)


def pick_downloaded_file() -> Path:
    """Open a file dialog starting in Downloads to pick the daily GP file."""
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    file_path = filedialog.askopenfilename(
        title="Select Downloaded GP File (CSV or Excel)",
        initialdir=Path.home() / "Downloads",
        filetypes=[
            ("CSV and Excel files", "*.csv *.xlsx"),
            ("CSV files", "*.csv"),
            ("Excel files", "*.xlsx"),
            ("All files", "*.*"),
        ],
    )
    root.destroy()
    if not file_path:
        print("No file selected. Exiting.")
        sys.exit(0)
    return Path(file_path)


def read_downloaded_rows(downloaded_path: Path, start_row: int) -> list[tuple[int, tuple]]:
    """Read rows from a .csv or .xlsx download starting at start_row."""
    suffix = downloaded_path.suffix.lower()

    if suffix == ".csv":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(downloaded_path, "r", encoding=enc, newline="") as f:
                    return [
                        (row_num, tuple(row))
                        for row_num, row in enumerate(csv.reader(f), start=1)
                        if row_num >= start_row
                    ]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"Could not decode CSV file: {downloaded_path.name}")

    if suffix == ".xlsx":
        wb_dl = load_workbook(downloaded_path, data_only=True, read_only=True)
        try:
            ws_dl = wb_dl.worksheets[0]
            return list(
                enumerate(
                    ws_dl.iter_rows(min_row=start_row, min_col=1, max_col=9, values_only=True),
                    start=start_row,
                )
            )
        finally:
            wb_dl.close()

    raise ValueError(
        f"Unsupported file type '{suffix}'. Select a .csv or .xlsx file "
        "(if it is .xls, open it in Excel and use Save As -> .xlsx)."
    )


def last_filled_row(ws, cols: range, start_row: int) -> int:
    """Find the last row with data in any of the given columns (ignores blank formatted rows)."""
    for r in range(ws.max_row, start_row - 1, -1):
        for c in cols:
            val = ws.cell(row=r, column=c).value
            if val is not None and str(val).strip() != "":
                return r
    return start_row - 1


def backup_master(master_path: Path, backup_dir: Path) -> None:
    backup_dir.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    dest = backup_dir / f"{master_path.stem}_{timestamp}{master_path.suffix}"
    shutil.copy2(master_path, dest)
    print(f"Backup saved: {dest}")


def sync_gp(master_path: Path, downloaded_path: Path) -> None:
    if not master_path.exists():
        raise FileNotFoundError(f"Master file not found: {master_path.resolve()}")

    # Keep data_only=False so existing formulas in the master sheet are preserved
    wb_master = load_workbook(master_path)
    if MASTER_SHEET_NAME not in wb_master.sheetnames:
        raise ValueError(
            f"Sheet '{MASTER_SHEET_NAME}' not found. "
            f"Available sheets: {wb_master.sheetnames}"
        )
    ws_master = wb_master[MASTER_SHEET_NAME]

    # Collect existing GP LGD Codes from Column G (index 7)
    existing_codes = {
        normalize_code(ws_master.cell(row=r, column=7).value)
        for r in range(MASTER_DATA_START_ROW, ws_master.max_row + 1)
    }
    existing_codes.discard("")

    rows = read_downloaded_rows(downloaded_path, DOWNLOAD_DATA_START_ROW)

    new_rows = []
    skipped_existing = 0
    skipped_status = 0
    missing_code_rows = []

    for row_num, row_vals in rows:
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue

        if len(row_vals) < 9:
            row_vals = row_vals + (None,) * (9 - len(row_vals))

        # 0-indexed: 1=B, 2=C, 3=D, 4=E, 5=F (GP Name), 6=G (GP LGD Code), 8=I (Status)
        gp_name = row_vals[5]
        gp_code = row_vals[6]
        status = row_vals[8]

        # 1. Filter for Status == damo_approved
        if normalize_text(status) != TARGET_STATUS:
            skipped_status += 1
            continue

        # 2. Validate GP LGD Code
        norm_code = normalize_code(gp_code)
        if not norm_code:
            missing_code_rows.append((row_num, gp_name))
            continue

        # 3. Skip if GP LGD Code already exists in master (or earlier in this download)
        if norm_code in existing_codes:
            skipped_existing += 1
            continue

        # 4. Prepare Columns B to G (indices 1..6); convert E (4) and G (6) to int
        b_to_g = [
            clean_cell_value(row_vals[col_i], is_numeric_code=(col_i in (4, 6)))
            for col_i in range(1, 7)
        ]
        b_to_g[0] = format_state(b_to_g[0])
        new_rows.append(b_to_g)
        existing_codes.add(norm_code)

    if not new_rows:
        print("No new 'damo_approved' GPs found. Master file was not modified.")
    else:
        backup_master(master_path, BACKUP_DIR)

        last_data_row = last_filled_row(ws_master, cols=range(2, 8), start_row=MASTER_DATA_START_ROW)
        start_write_row = last_data_row + 1
        template_row = last_data_row if last_data_row >= MASTER_DATA_START_ROW else None
        next_sl = get_next_sl_no(ws_master, last_data_row, MASTER_DATA_START_ROW)

        write_row = start_write_row
        for b_to_g in new_rows:
            # Column A: Sl.No (bold)
            cell_a = ws_master.cell(row=write_row, column=1, value=next_sl)
            apply_cell_style(ws_master, template_row, cell_a, force_bold=True)

            # Columns B:G (Column B is bold)
            for offset, val in enumerate(b_to_g):
                cell = ws_master.cell(row=write_row, column=2 + offset, value=val)
                apply_cell_style(ws_master, template_row, cell, force_bold=(offset == 0))

            # Column J: Type
            cell_j = ws_master.cell(row=write_row, column=10, value=DEFAULT_TYPE)
            apply_cell_style(ws_master, template_row, cell_j)

            # Column K: Quantity(Nos)
            cell_k = ws_master.cell(row=write_row, column=11, value=DEFAULT_QUANTITY)
            apply_cell_style(ws_master, template_row, cell_k)

            next_sl += 1
            write_row += 1

        try:
            wb_master.save(master_path)
        except PermissionError:
            print(f"\nERROR: Could not save '{master_path.name}'. Close it in Excel and run again.")
            sys.exit(1)

        print(f"\nAdded {len(new_rows)} new row(s) (rows {start_write_row}–{write_row - 1}):")
        for idx, r in enumerate(new_rows, start=next_sl - len(new_rows)):
            print(f"  - #{idx} | {r[0]} | {r[4]} | LGD: {r[5]} | {DEFAULT_TYPE} | Qty: {DEFAULT_QUANTITY}")

    print(
        f"\nSkipped: {skipped_existing} already in master (damo_approved), "
        f"{skipped_status} other status."
    )

    if missing_code_rows:
        print("\nWARNING — 'damo_approved' rows skipped due to missing GP LGD Code (check manually):")
        for r_num, name in missing_code_rows:
            print(f"  - Download Row {r_num}: {name}")


if __name__ == "__main__":
    downloaded = pick_downloaded_file()
    print(f"Processing: {downloaded.name}")
    sync_gp(MASTER_FILE, downloaded)