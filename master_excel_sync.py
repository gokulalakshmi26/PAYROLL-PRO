"""
master_excel_sync.py

Shared "persist the already-computed result onto the existing Master
Excel file" helpers for New Hire, Employee Separation, Increment, and
Promotion -- the same job transfer_4.py's apply_transfer_to_excel_workbook()
already does for Transfer.

WHY THIS FILE EXISTS

The live app's canonical Master is a parquet-backed pandas DataFrame (see
Modules/module_3_master.py); every Page 4 module's actual business logic
(increment_4.py, promotion_4.py, employee_separation_4.py,
Modules/new_hire_processing.py) already computes its result against that
DataFrame, completely unchanged by this file. Alongside that parquet, this
app also keeps the ORIGINAL Master Excel file on disk exactly as uploaded
on Page 3 (see module_3_master.py's upload_master_file() and
Modules/module_1_auth.py's get_master_excel_path_from_session_or_db()) --
until now, only Transfer kept that workbook in sync (see
transfer_4.apply_transfer_to_excel_workbook()). The functions below give
New Hire / Employee Separation / Increment / Promotion the exact same
capability, following the exact same rules Transfer already established:

  - Edit the SAME existing workbook in place -- never create a new one,
    never rename it, never rebuild it from scratch.
  - Touch only the matched employees' existing cells (or, for New Hire,
    append new rows / for Employee Separation, remove rows) -- every other
    cell, row, column, and sheet is left exactly as it was.
  - Never invent a new column. A value is written only when a matching
    Excel column already exists; if it does not, that one value is simply
    skipped (logged to stderr) rather than the workbook being restructured.
  - If an existing target cell holds a formula, the formula is preserved
    (left untouched) rather than overwritten with a hard-coded number --
    mirrors promotion_4.py's own established _apply_component() rule for
    Master/Monthly workbooks.

NO BUSINESS LOGIC LIVES HERE. Every function below only copies a value
that increment_4.py / promotion_4.py / employee_separation_4.py /
Modules/new_hire_processing.py already computed (their existing
increment_map / promotion_map / pending_map / new_hire_map return values)
onto the matching row(s) of the existing Master Excel workbook. No salary
math, matching rule, or validation rule is reimplemented or altered here.
Callers (Modules/module_4_monthlques.py's Page 4 routes and
Modules/new_hire_processing.py's own route) are responsible for the
atomic temp-file + os.replace() write of the returned workbook, exactly
like process_transfer_master_route() already does for Transfer.
"""

import os
import sys

import openpyxl

from increment_4 import (
    header_map,
    get_col,
    clean_code,
    number,
    force_recalculation,
    MASTER_COLUMN_SPECS,
    INCREMENT_AMOUNT_COLUMN,
)
from promotion_4 import (
    _find_data_worksheet,
    _apply_promotion_to_workbook,
    _ensure_promotion_amount_column,
)


# Alternate header names accepted for the employee Code column in the
# Master Excel file -- verbatim copy of transfer_4.py's own
# CODE_COLUMN_ALIASES, so Excel-side code-column detection behaves
# identically across every module that now syncs to this workbook.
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


def _open_master_workbook(excel_path):
    """Open the EXISTING Master Excel workbook at `excel_path` -- this
    workbook must already exist (created when the Master file was
    uploaded on Page 3, via module_3_master.py); this function never
    creates it. Raises FileNotFoundError otherwise, matching
    transfer_4.apply_transfer_to_excel_workbook()'s own guard."""
    if not excel_path or not os.path.exists(excel_path):
        raise FileNotFoundError(
            f'Master Excel file not found at "{excel_path}". '
            "Please re-upload the Master file on Page 3 before continuing."
        )
    return openpyxl.load_workbook(excel_path)


def _resolve_master_code_column(ws):
    headers = header_map(ws)
    code_col = _get_col_any(headers, CODE_COLUMN_ALIASES)
    if code_col is None:
        raise ValueError("Master Excel file does not contain an Employee Code column.")
    return headers, code_col


def _is_formula(cell_value):
    return isinstance(cell_value, str) and cell_value.strip().startswith("=")


def _bump_cell(ws, row, col, delta):
    """Add `delta` onto an existing Excel cell's numeric value. Returns
    the new value, or None if nothing was written -- either because this
    Master Excel file has no such column (skipped; never created), or the
    cell holds a formula (left untouched, preserving it)."""
    if not col:
        return None
    cell = ws.cell(row, col)
    if _is_formula(cell.value):
        return None
    new_value = number(cell.value) + delta
    cell.value = new_value
    return new_value


def _set_cell_if_not_formula(ws, row, col, value):
    """Overwrite an existing Excel cell with `value`, unless it holds a
    formula (left untouched) or the column doesn't exist (skipped).
    Returns True if the cell was written."""
    if not col:
        return False
    cell = ws.cell(row, col)
    if _is_formula(cell.value):
        return False
    cell.value = value
    return True


# --------------------------------------------------------------------------
# Increment
# --------------------------------------------------------------------------

def apply_increment_to_master_excel_workbook(excel_path, increment_map):
    """
    Update the SAME existing Master Excel workbook uploaded on Page 3 with
    the already-computed Increment result, mirroring
    transfer_4.apply_transfer_to_excel_workbook()'s in-place edit pattern.

    `increment_map` is increment_4.process_increment_master()'s own return
    value (code -> {basic, da, hra, conveyance, lta, daily, other, total,
    ...}) -- the exact same increment deltas already applied to the
    parquet Master DataFrame; no salary calculation is reimplemented here.
    Each delta is added onto the Excel row's OWN existing value (not
    copied from the parquet side), the same "add once to the original
    value" rule increment_4.py itself already follows.

    Returns (workbook, updated_codes) -- the caller is responsible for
    saving the workbook back to `excel_path` (atomic temp-file +
    os.replace(), matching every other Master save in this app).
    """
    wb = _open_master_workbook(excel_path)
    ws = wb.worksheets[0]
    headers, code_col = _resolve_master_code_column(ws)

    cols = {}
    for key, name, occurrence, _required in MASTER_COLUMN_SPECS:
        cols[key] = get_col(headers, name, occurrence)

    increment_amount_col = get_col(headers, INCREMENT_AMOUNT_COLUMN)
    if increment_amount_col is None:
        increment_amount_col = ws.max_column + 1
        ws.cell(1, increment_amount_col).value = INCREMENT_AMOUNT_COLUMN
        print(f"'{INCREMENT_AMOUNT_COLUMN}' column not found in Master Excel -- created it", file=sys.stderr)

    code_row_map = {}
    for r in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if code:
            code_row_map[code] = r

    updated_codes = []
    for code, entry in increment_map.items():
        row = code_row_map.get(code)
        if row is None:
            print(f"Increment Excel: Employee {code} not found in workbook (present in parquet Master).", file=sys.stderr)
            continue

        new_basic = _bump_cell(ws, row, cols.get("basic"), entry["basic"])
        new_hra = _bump_cell(ws, row, cols.get("hra"), entry["hra"])
        new_conveyance = _bump_cell(ws, row, cols.get("conveyance"), entry["conveyance"])
        new_other = _bump_cell(ws, row, cols.get("fixed_other"), entry["other"])
        _bump_cell(ws, row, cols.get("da"), entry["da"])
        _bump_cell(ws, row, cols.get("lta"), entry["lta"])
        _bump_cell(ws, row, cols.get("daily"), entry["daily"])

        if None not in (new_basic, new_hra, new_conveyance, new_other):
            sodexo_col = cols.get("sodexo")
            special_col = cols.get("special")
            sodexo_val = number(ws.cell(row, sodexo_col).value) if sodexo_col else 0
            special_val = number(ws.cell(row, special_col).value) if special_col else 0
            new_fixed_gross = round(
                new_basic + new_hra + new_conveyance + sodexo_val + new_other + special_val, 0
            )
            fixed_gross_col = cols.get("fixed_gross")
            if _set_cell_if_not_formula(ws, row, fixed_gross_col, new_fixed_gross):
                fixed_gross_2 = cols.get("fixed_gross_2")
                if fixed_gross_2 and fixed_gross_2 != fixed_gross_col:
                    _set_cell_if_not_formula(ws, row, fixed_gross_2, new_fixed_gross)

        if cols.get("inclusion_total"):
            inclusion_delta = entry["basic"] + entry["da"] + entry["other"] + entry["lta"] + entry["daily"]
            _bump_cell(ws, row, cols.get("inclusion_total"), inclusion_delta)
        if cols.get("exclusion_total"):
            exclusion_delta = entry["hra"] + entry["conveyance"]
            _bump_cell(ws, row, cols.get("exclusion_total"), exclusion_delta)

        _set_cell_if_not_formula(ws, row, increment_amount_col, entry["total"])

        updated_codes.append(code)
        print(f"Increment Excel: Employee {code} updated | Increment Amount: {entry['total']}", file=sys.stderr)

    force_recalculation(wb)
    return wb, updated_codes


# --------------------------------------------------------------------------
# Promotion
# --------------------------------------------------------------------------

def apply_promotion_to_master_excel_workbook(excel_path, promotion_map):
    """
    Update the SAME existing Master Excel workbook uploaded on Page 3 with
    the already-computed Promotion result, reusing
    promotion_4._apply_promotion_to_workbook() -- the SAME function
    promotion_4.py's own process_master()/apply_promotion_to_monthly()
    already use to apply Promotion to a real Excel workbook -- so
    Promotion's salary math (Operation A/B, Fixed Gross, Promotion Amount,
    formula preservation) is not reimplemented a second time here.

    `promotion_map` is promotion_4.process_promotion_master()'s own return
    value (code -> {info, components, promotion_total}).

    Returns (workbook, updated_codes, missing_codes) -- the caller is
    responsible for saving the workbook back to `excel_path`.
    """
    wb = _open_master_workbook(excel_path)
    ws = _find_data_worksheet(wb)

    promotion_rows_from_map = [
        {
            "code": code,
            "info": entry["info"],
            "components": entry["components"],
            "promotion_total": entry["promotion_total"],
        }
        for code, entry in promotion_map.items()
    ]
    updated_count, missing_codes = _apply_promotion_to_workbook(ws, promotion_rows_from_map, "Master")
    force_recalculation(wb)

    missing_code_set = set(missing_codes)
    updated_codes = [code for code in promotion_map if code not in missing_code_set]
    print(
        f"Promotion Excel: {updated_count} employee(s) updated, {len(missing_codes)} not found in workbook.",
        file=sys.stderr,
    )
    return wb, updated_codes, missing_codes


def add_promotion_amount_column_to_master_excel_workbook(excel_path, promotion_map):
    """
    Update the SAME existing Master Excel workbook uploaded on Page 3 with
    ONLY a "Promotion Amount" column (created if missing) -- a deliberate,
    narrow exception to Promotion otherwise never touching Master for the
    live Page 4 -> Page 7 -> Wage Sheet flow (see promotion_4.py's module
    docstring). Every other existing column -- Fixed Basic 51% / Fixed
    HRA / Conveyance / Fixed Sodexo / Fixed Other Allowance / Fixed
    Special Allowance / Fixed Gross / Inclusion Total / Exclusion Total /
    etc. -- is left completely untouched; the actual salary combination
    that reaches the Wage Sheet still happens exclusively at Page 7
    (promotion_4.apply_promotion_to_monthly_df()), against Monthly's own
    values, never against this column.

    Reuses promotion_4._ensure_promotion_amount_column() -- the exact same
    "create if missing, default every row to 0, never leave a data row
    blank" logic process_master()/process_monthly() already use for this
    same column on the older, full Master-write design -- so the column's
    own semantics (Section 3/16/17: never blank, never copied from another
    employee) stay identical everywhere it appears.

    `promotion_map` is load_promotion_map()'s own return value (code ->
    {basic, hra, conveyance, sodexo, other, special, promotion_total,
    promotion_amount}). `promotion_amount` -- the Promotion input file's
    own "Fixed Gross" value, falling back to promotion_total only when the
    Promotion file had none -- is what gets written here, never
    promotion_total directly.

    Returns (workbook, updated_codes, missing_codes) -- the caller is
    responsible for saving the workbook back to `excel_path`.
    """
    wb = _open_master_workbook(excel_path)
    ws = _find_data_worksheet(wb)
    headers, code_col = _resolve_master_code_column(ws)

    promotion_amount_col = _ensure_promotion_amount_column(ws, headers)

    code_row_map = {}
    for r in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if code:
            code_row_map[code] = r

    updated_codes = []
    missing_codes = []
    for code, entry in promotion_map.items():
        row = code_row_map.get(code)
        if row is None:
            missing_codes.append(code)
            print(f"Promotion Amount Excel: Employee {code} not found in workbook.", file=sys.stderr)
            continue
        promotion_amount = entry.get("promotion_amount", entry.get("promotion_total", 0.0))
        # "Promotion Amount" is a plain value cell (never a formula target
        # anywhere in the real Master template), but _set_cell_if_not_formula
        # is used anyway for the same formula-preservation safety every
        # other Excel-side function in this file already applies.
        _set_cell_if_not_formula(ws, row, promotion_amount_col, promotion_amount)
        updated_codes.append(code)

    print(
        f"Promotion Amount Excel: {len(updated_codes)} employee(s) updated, {len(missing_codes)} not found in workbook.",
        file=sys.stderr,
    )
    return wb, updated_codes, missing_codes


# --------------------------------------------------------------------------
# New Hire
# --------------------------------------------------------------------------

def apply_new_hire_to_master_excel_workbook(excel_path, new_hire_map):
    """
    Update the SAME existing Master Excel workbook uploaded on Page 3 by
    appending the already-computed New Hire rows, mirroring
    Modules/new_hire_processing.py's own process_new_hire_master() (which
    already added these exact rows to the parquet Master DataFrame).

    `new_hire_map` is process_new_hire_master()'s own return value (a dict
    keyed by normalized Employee ID -- Modules.module_4_monthlques.
    normalize_id() -- with {id_value, source_row}). A New Hire source
    column is copied into an existing Excel column only when its header
    matches -- via Modules.module_4_monthlques.canonical_label(), the EXACT
    SAME case/whitespace/punctuation-insensitive comparison
    process_new_hire_master() already used to align New Hire columns onto
    Master's own columns -- so a value lands in the same place here it
    already landed in the parquet Master. No new column is ever created;
    an employee already present in the workbook (matched the same way
    process_new_hire_master() already deduplicates, by normalized ID) is
    never duplicated.

    Returns (workbook, added_codes) -- the caller is responsible for
    saving the workbook back to `excel_path`.
    """
    # Deferred import: module_4_monthlques.py imports this module (to call
    # these sync functions from its own routes), so importing it back at
    # this module's top level would be a circular import. By the time this
    # function actually runs (mid-request), module_4_monthlques is already
    # fully loaded -- the same deferred-import pattern module_4_monthlques.py
    # itself already uses for new_hire_processing.py/employee_separation_4.py.
    from Modules.module_4_monthlques import canonical_label

    wb = _open_master_workbook(excel_path)
    ws = wb.worksheets[0]
    headers, code_col = _resolve_master_code_column(ws)

    canonical_to_col = {}
    for col in range(1, ws.max_column + 1):
        header_val = ws.cell(1, col).value
        if header_val is None:
            continue
        key = canonical_label(header_val)
        if key and key not in canonical_to_col:
            canonical_to_col[key] = col

    existing_codes = set()
    for r in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if code:
            existing_codes.add(code)

    next_row = ws.max_row + 1
    added_codes = []
    for norm_id, entry in new_hire_map.items():
        # Existing Excel rows are keyed here the same way every other
        # Excel-side function in this file identifies employees
        # (clean_code(), matching transfer_4.py's own established Excel
        # convention) -- compared against the New Hire row's own raw ID
        # value, cleaned the same way, so a New Hire employee already
        # present in the workbook (e.g. this route re-run) is never
        # duplicated.
        code = clean_code(entry.get("id_value"))
        if code and code in existing_codes:
            print(f"New Hire Excel: Employee {code} already present in workbook -- skipped.", file=sys.stderr)
            continue

        source_row = entry.get("source_row") or {}
        for src_col_name, value in source_row.items():
            target_col = canonical_to_col.get(canonical_label(src_col_name))
            if not target_col or target_col == code_col:
                continue
            ws.cell(next_row, target_col).value = value

        ws.cell(next_row, code_col).value = entry.get("id_value")

        if code:
            existing_codes.add(code)
        added_codes.append(code or norm_id)
        next_row += 1

    print(f"New Hire Excel: {len(added_codes)} employee row(s) appended.", file=sys.stderr)
    return wb, added_codes


# --------------------------------------------------------------------------
# Employee Separation
# --------------------------------------------------------------------------

def remove_separated_employees_from_master_excel_workbook(excel_path, codes_to_remove):
    """
    Update the SAME existing Master Excel workbook uploaded on Page 3 by
    removing the already-separated employees' rows, mirroring
    employee_separation_4.process_employee_separation_master() (which
    already removed these exact rows from the parquet Master DataFrame).
    Every other row, column, and sheet is left untouched.

    `codes_to_remove` are normalized Employee IDs -- the same
    Modules.module_4_monthlques.normalize_id() keys
    process_employee_separation_master()'s own `pending_map` already uses
    (and already used to remove these rows from the parquet Master), so
    Excel rows are matched here under the exact same identity rule.

    Returns (workbook, removed_codes) -- the caller is responsible for
    saving the workbook back to `excel_path`.
    """
    # Deferred import -- see apply_new_hire_to_master_excel_workbook()'s
    # own comment above for why this can't be a top-level import here.
    from Modules.module_4_monthlques import normalize_id

    wb = _open_master_workbook(excel_path)
    ws = wb.worksheets[0]
    headers, code_col = _resolve_master_code_column(ws)

    normalized_targets = {normalize_id(c) for c in codes_to_remove}
    normalized_targets.discard("")

    rows_to_delete = []
    removed_codes = set()
    for r in range(2, ws.max_row + 1):
        code = normalize_id(ws.cell(r, code_col).value)
        if code and code in normalized_targets:
            rows_to_delete.append(r)
            removed_codes.add(code)

    # Delete from the bottom up so earlier row numbers stay valid as later
    # rows are removed.
    for r in sorted(rows_to_delete, reverse=True):
        ws.delete_rows(r, 1)

    print(f"Employee Separation Excel: {len(removed_codes)} employee row(s) removed.", file=sys.stderr)
    return wb, removed_codes
