"""
transfer_4.py

Transfer processing for Page 4 ("Any Transfers?").

This module is the single source of truth for the Transfer business rules
described below. It is called from Modules/module_4_monthlques.py's Page 4
Continue workflow (see process_transfer_master_route()) -- it is not a
separate application, page, or Continue button.

Business rules:

  - Employees are matched by Employee Code against the Master file. Matching
    is always Transfer Code -> Employee Code, via a code -> row map; every
    row in the Transfer file is processed, never only the first.
  - Transfer has exactly one responsibility: update the employee's value in
    the Master file's ALREADY-EXISTING "Location" column. It never writes
    Employee Name, Branch, Division, Department, or any other Master
    column, and it never touches a salary/amount column (Fixed Gross,
    Basic, HRA, DA, etc.).
  - The Master file's "Location" column must already exist -- Transfer
    never creates a new column (no "New Location", "Transfer Location",
    "Location_x"/"Location_y", etc.). If Master has no "Location" column,
    processing fails with a clear error instead of inventing one.
  - A matched employee's Location is only overwritten when the Transfer
    file has a NON-BLANK value for it (an existing value is never
    overwritten with blank data).
  - Unlike Increment/Promotion, Transfer has no Monthly Wage Sheet phase --
    it is a single-phase, Master-only update, applied immediately when
    Page 4's Continue is clicked.
  - A Transfer Code that is not found in Master is logged and skipped; it
    does not stop processing of the remaining employees.

The real Transfer file used by this app (see Sample/Transfer template.xlsx)
is deliberately minimal -- just "Code" and "Transfer To" (the destination
location). To stay compatible with that file while also accepting a
Transfer file that literally spells its column "Location", the location
value is resolved from the Transfer file via a small alias list -- see
SOURCE_LOCATION_ALIASES.

DataFrame-only for the Master DataFrame side, because the live app's
canonical Master is a parquet-backed pandas DataFrame with no live formulas
(see increment_4.py's own module docstring for the same architectural
note) -- process_transfer_master() below only computes the updated
DataFrame; process_transfer_master_route() (Modules/module_4_monthlques.py)
persists it to the canonical parquet path, exactly like every other Page 4
feature.

Alongside that parquet, this app also keeps the ORIGINAL Master Excel file
on disk exactly as uploaded on Page 3 -- same filename, same bytes, saved
once by module_3_master.py's upload_master_file() (see
get_master_excel_path_from_session_or_db() in Modules/module_1_auth.py for
how it's located). Transfer must update that SAME existing workbook in
place -- never create a new one, never rename it, and never rebuild it
from scratch -- so apply_transfer_to_excel_workbook() below opens it with
openpyxl, edits only the matched employees' existing "Location" cells, and
leaves every other cell/row/column untouched. It raises if that workbook
does not already exist, rather than creating one itself, since Transfer's
job is to edit the existing Master file, not to produce a new output file.
"""

import io
import os
import sys

import openpyxl
import pandas as pd

from increment_4 import header_map, get_col, clean_code, _find_dataframe_column


# The one and only Master column Transfer is allowed to write.
LOCATION_COLUMN_NAME = "Location"

# Alternate header names accepted from the *source* Transfer file for the
# location value, tried in order. This is what lets the real
# Sample/Transfer template.xlsx ("Code" + "Transfer To") resolve onto the
# Master's "Location" column.
SOURCE_LOCATION_ALIASES = [
    "Location", "New Location", "Transfer To", "Destination",
    "New Site", "New Place",
]

# Alternate header names accepted for the employee Code column itself.
CODE_COLUMN_ALIASES = [
    "Code", "Employee Code", "Emp Code", "Employee ID", "Emp ID", "ID",
    "EmpID", "Employee_ID", "Staff ID", "Staff_ID", "Employee No",
    "Employee_No", "Emp No", "Emp_No", "Token No", "Token_No",
]


def _get_col_any(headers, names):
    """Return the first column index found for any of `names` (in order)."""
    for name in names:
        col = get_col(headers, name)
        if col is not None:
            return col
    return None


def _load_transfer_rows(transfer_file_content):
    """Parse every employee row out of the Transfer workbook.

    Returns a list of dicts: {code, location}. Raises ValueError if the
    Transfer file has no recognizable Code column, no recognizable
    Location column, or if no rows were found.
    """
    if not transfer_file_content:
        raise ValueError("Transfer file was not uploaded.")

    wb = openpyxl.load_workbook(io.BytesIO(transfer_file_content), data_only=True, keep_links=True)
    ws = wb.worksheets[0]

    headers = header_map(ws)
    code_col = _get_col_any(headers, CODE_COLUMN_ALIASES)
    if code_col is None:
        raise ValueError("Transfer Excel does not contain an Employee Code column.")

    location_col = _get_col_any(headers, SOURCE_LOCATION_ALIASES)
    if location_col is None:
        raise ValueError("Transfer Excel does not contain a Location column.")

    rows = []
    for r in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if not code:
            continue

        raw_location = ws.cell(r, location_col).value
        location = str(raw_location).strip() if raw_location is not None else ""
        if not location:
            continue

        rows.append({"code": code, "location": location})

    if not rows:
        raise ValueError("No Transfer records were found.")

    return rows


def process_transfer_master(transfer_file_content, master_df, code_column):
    """
    Apply Transfer to the Master DataFrame immediately (Page 4 Continue).

    Updates only the employee's value in Master's already-existing
    "Location" column. Transfer is single-phase and Master-only -- unlike
    Increment/Promotion there is no Monthly Wage Sheet application to
    defer, since Transfer never touches a salary/amount column.

    `code_column` is the employee-code column name in master_df, already
    resolved by the caller (e.g. via select_best_id_column()/POSSIBLE_ID_COLS).

    Returns a dict with: updated_master_df, transfer_map, missing_rows,
    employees_processed, employees_matched, missing_employee_records,
    location_column (the actual Master column name that was updated).
    """
    print("Transfer processing started (Master phase)", file=sys.stderr)

    if not transfer_file_content:
        raise ValueError("Transfer file was not uploaded.")
    if master_df is None or master_df.empty:
        raise ValueError("Master file not found.")
    if not code_column or code_column not in master_df.columns:
        raise ValueError("Could not find Employee Code column in Master file.")

    # The Master's "Location" column must already exist -- Transfer never
    # creates one (Section 1/5 of the spec). Resolved via the same
    # alias-aware lookup increment_4.py/promotion_4.py already use, so a
    # Master column literally named "Location" (or a harmless case/
    # whitespace variant of it) is found, but nothing is invented.
    location_column = _find_dataframe_column(master_df.columns, LOCATION_COLUMN_NAME)
    if location_column is None:
        raise ValueError('The existing "Location" column was not found in the Master File.')

    transfer_rows = _load_transfer_rows(transfer_file_content)
    print(f"Transfer records loaded: {len(transfer_rows)}", file=sys.stderr)

    updated_df = master_df.copy()
    code_series = updated_df[code_column].astype(str).str.strip().str.upper()

    transfer_map = {}
    missing_codes = []
    updated_count = 0

    for entry in transfer_rows:
        code = entry["code"]
        transfer_map[code] = entry

        matches = updated_df.index[code_series == code]
        if len(matches) == 0:
            missing_codes.append(code)
            print(f"Transfer Master: Employee {code} not found.", file=sys.stderr)
            continue

        idx = matches[0]
        updated_df.at[idx, location_column] = entry["location"]
        updated_count += 1

        print(f"Transfer employee matched: {code} | Location updated: {entry['location']}", file=sys.stderr)

    if updated_count == 0:
        raise ValueError("Transfer file was processed, but no employee Code matched the Master file.")

    missing_rows = [[code, "Master"] for code in missing_codes]
    missing_code_set = set(missing_codes)
    matched_codes = [code for code in transfer_map if code not in missing_code_set]

    print(f"Master Transfer processing completed. Employees updated: {updated_count}", file=sys.stderr)

    return {
        "updated_master_df": updated_df,
        "transfer_map": transfer_map,
        "matched_codes": matched_codes,
        "missing_rows": missing_rows,
        "employees_processed": len(transfer_rows),
        "employees_matched": updated_count,
        "missing_employee_records": len(missing_rows),
        "location_column": location_column,
    }


def apply_transfer_to_excel_workbook(excel_path, transfer_map, matched_codes):
    """
    Open the EXISTING Master Excel workbook at `excel_path` and update only
    the already-matched employees' "Location" cells, in place -- this
    workbook must already exist (created when the Master file was uploaded
    on Page 3, via module_3_master.py); this function never creates it.

    `transfer_map` is process_transfer_master()'s own return value (code ->
    {code, location}); `matched_codes` restricts which of those codes to
    actually apply here (the ones process_transfer_master() already
    confirmed exist in the Master DataFrame) -- an employee absent from the
    workbook is silently skipped rather than added, matching the "no new
    rows/columns" rule everywhere else in this module.

    Every other cell, row, and column in the workbook -- and every other
    sheet -- is left exactly as it was.

    Returns the modified in-memory `openpyxl.Workbook` (the caller is
    responsible for saving it back to `excel_path`, so it can do so via the
    same atomic temp-file + os.replace() pattern used for the parquet Master).
    Raises FileNotFoundError if the workbook does not exist, and ValueError
    if it has no recognizable Code or Location column.
    """
    if not excel_path or not os.path.exists(excel_path):
        raise FileNotFoundError(
            f'Master Excel file not found at "{excel_path}". '
            "Please re-upload the Master file on Page 3 before running Transfer."
        )

    wb = openpyxl.load_workbook(excel_path)
    ws = wb.worksheets[0]

    headers = header_map(ws)
    code_col = _get_col_any(headers, CODE_COLUMN_ALIASES)
    if code_col is None:
        raise ValueError("Master Excel file does not contain an Employee Code column.")

    location_col = get_col(headers, LOCATION_COLUMN_NAME)
    if location_col is None:
        raise ValueError('The existing "Location" column was not found in the Master Excel file.')

    code_row_map = {}
    for r in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if code:
            code_row_map[code] = r

    updated_codes = []
    for code in matched_codes:
        row = code_row_map.get(code)
        if row is None:
            print(f"Transfer Excel: Employee {code} not found in workbook (present in parquet Master).", file=sys.stderr)
            continue
        ws.cell(row, location_col).value = transfer_map[code]["location"]
        updated_codes.append(code)

    return wb, updated_codes
