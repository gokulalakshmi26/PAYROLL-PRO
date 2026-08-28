"""
promotion_4.py

Promotion processing for Page 4 ("Any Promotions?") -> Page 7 (Monthly
Excel + Attendance upload) -> Wage Sheet.

This module is the single source of truth for the Promotion business rules
described below. It is called from Modules/module_4_monthlques.py's Page 4
Continue (load_promotion_map) and Page 7 Continue
(apply_promotion_to_monthly_df) workflows -- it is not a separate
application, page, or Continue button.

LIVE APP FLOW (Page 4 -> Page 7 -> Wage Sheet) -- read this first:

  Promotion's SALARY components (Basic/HRA/Conveyance/Sodexo/Other/
  Special) are never written into the Master file for this flow -- only a
  single, dedicated "Promotion Amount" column is (see
  add_promotion_amount_to_master_df() below), purely for visibility next
  to an employee's Master record; it is never read back from anywhere
  downstream. That column's value is the Promotion input file's OWN
  "Fixed Gross" cell for that employee (read as-is, never recalculated,
  when the file provides one -- see `promotion_amount` in
  _load_promotion_rows()/load_promotion_map()); it falls back to
  promotion_total (the sum of the six components, unchanged) only when
  the Promotion file has no "Fixed Gross" column/value for that row. No
  column literally named "Fixed Gross" is ever created on Master or
  Monthly by this flow. Once Monthly is uploaded at Page 7 Continue,
  apply_promotion_to_monthly_df() adds each employee's Promotion
  components directly onto that SAME employee's Monthly figures (a plain
  add, matched by Code, never by row number):

      Final Basic             = Monthly Basic             + Promotion Basic
      Final HRA               = Monthly HRA               + Promotion HRA
      Final Sodexo            = Monthly Sodexo             + Promotion Sodexo
      Final Other Allowance   = Monthly Other Allowance    + Promotion Other Allowance
      Final Special Allowance = Monthly Special Allowance  + Promotion Special Allowance
      Final Conveyance        = Monthly Conveyance         + Promotion Conveyance (if present)

  That combined value is what the EXISTING payroll calculation
  (Modules/module_6_pfmode.calculate_payroll_components(), unchanged) and
  the Wage Sheet then use -- Promotion is added exactly once, never
  recomputed or re-added afterwards. An employee absent from the
  Promotion file gets a 0 increment (Final value = Monthly value,
  unchanged). See apply_promotion_to_monthly_df()'s own docstring for
  exactly why this must be a literal DataFrame-level add rather than the
  Fixed-Gross-delta cascade the Master-side functions below use.

  Increment, and every other footing component, is untouched by any of
  this -- Increment keeps writing into the Master file exactly as before;
  Promotion no longer does.

Business rules for the functions below this point in the file (process_master,
process_monthly, process_promotion, process_promotion_master,
apply_promotion_to_monthly, _apply_promotion_map_to_dataframe) -- an OLDER
design that DOES write Promotion into the Master file, kept only for the
standalone desktop tool (run_promotion_excel_tool()/run_promotion_tool.py)
and any other direct, non-live-app caller. The live app's Page 4/Page 7
flow described above does NOT call any of these any more:

  - Employees are matched by "Code" against the Master and Monthly files.
    Matching is always Promotion Code -> Employee Code, via a code -> row
    map; never by row number/index.
  - Every row in the Promotion file is processed (not just the first).
  - For a matched employee, these info fields are updated only when the
    Promotion file has a NON-BLANK value for them (an existing value is
    never overwritten with blank data):
        Employee Name, Branch, Division, Department, Designation,
        Location, Category, Experience
  - Promotion Total ("Promotion Amount") = Fixed Basic 51% + Fixed HRA +
    Conveyance + Fixed Sodexo + Fixed Other Allowance +
    Fixed Special Allowance, where each of those six is the INCREMENT
    amount read from the Promotion file itself (not the employee's
    existing/final salary). This is computed in Python once, straight
    from the Promotion file, and reused everywhere -- it is NEVER
    recalculated as (new Fixed Gross - old Fixed Gross), never from the
    final Basic/HRA, and never after other payroll calculations. This
    prevents double counting and is validated against the six components
    before being trusted (see _load_promotion_rows).
  - Two separate operations happen per matched employee:
      Operation A -- each of the six salary components (Fixed Basic 51%,
      Fixed HRA, Conveyance, Fixed Sodexo, Fixed Other Allowance, Fixed
      Special Allowance) receives its OWN increment directly: existing
      value + that one component's increment from the Promotion file.
      Fixed Gross separately receives the Promotion Total: existing Fixed
      Gross + Promotion Total (see _fixed_gross_delta()) -- MINUS the
      Fixed Special Allowance increment, but ONLY on a workbook where
      "Fixed Other Allowance"'s own cell is confirmed to be a live
      remainder formula that nets Basic/HRA/Conveyance/Sodexo back out of
      Fixed Gross without doing the same for Special Allowance (some real
      Master templates are built this way); everywhere else -- including
      the live app's own parquet-backed Master DataFrame, which never has
      formulas at all -- the full, unreduced Promotion Total is used, so
      Fixed Gross always ends up consistent with the sum of the six
      just-updated components. Operation A does not feed into, and is
      independent of, the Fixed Gross update.
      Operation B -- a "Promotion Amount" column (created if missing) is
      written with the Promotion Total for every matched employee, and
      defaults to 0 for every employee not present in the Promotion file
      (never blank, never copied from another employee). This is kept
      entirely separate from any existing "Increment Amount" column.
  - If a target cell (Fixed Gross / Fixed Basic 51% / Fixed HRA /
    Conveyance / Fixed Sodexo / Fixed Other Allowance / Fixed Special
    Allowance) already contains an Excel formula, it is left untouched --
    the formula is preserved, never overwritten with a hard-coded number.
  - A Promotion Code that is not found in Master/Monthly is logged and
    skipped; it does not stop processing of the remaining employees.

Two integration surfaces are provided for that older design, because the
live app's canonical Master is a parquet-backed pandas DataFrame with no
live formulas (the original uploaded Master Excel file is discarded after
upload -- see Modules/module_3_master.py and increment_4.py's own
docstring for the same architectural note), while the Monthly Wage Sheet
really is an Excel workbook with live formulas at the point that older
design touches it:

  1. File-path / workbook API (process_master, process_monthly,
     process_promotion) -- a reusable, standalone API. Operates on real
     Excel workbooks on disk with openpyxl (data_only=False,
     keep_links=True) and preserves every existing formula, formatting,
     hyperlink and workbook structure it does not explicitly touch.

  2. DataFrame / bytes adapters (process_promotion_master,
     apply_promotion_to_monthly) -- share the exact same row parsing
     (_load_promotion_rows) and per-employee business rules as the
     file-path API above -- only the I/O container differs.
"""

import io
import os
import sys
from datetime import datetime, timezone
from tkinter import Tk, filedialog, messagebox

import openpyxl
import pandas as pd

from increment_4 import (
    header_map,
    get_col,
    clean_code,
    number,
    build_code_map,
    force_recalculation,
    _find_dataframe_column,
)


# Employee info fields updated on a matching employee, only when the
# Promotion file provides a non-blank value (Section 4 of the spec).
INFO_COLUMN_NAMES = {
    "employee_name": "Employee Name",
    "branch": "Branch",
    "division": "Division",
    "department": "Department",
    "designation": "Designation",
    "location": "Location",
    "category": "Category",
    "experience": "Experience",
}

# The six increment amounts read from the Promotion file that make up
# Promotion Total (Section 5). Missing columns default to 0 for every row
# rather than failing -- not every Promotion file changes every component.
COMPONENT_COLUMN_NAMES = {
    "basic": "Fixed Basic 51%",
    "hra": "Fixed HRA",
    "conveyance": "Conveyance",
    "sodexo": "Fixed Sodexo",
    "other": "Fixed Other Allowance",
    "special": "Fixed Special Allowance",
}

# Every one of the six salary components receives its own Promotion
# increment directly on the employee record (Operation A, Section 5-10 &
# 12), plus Fixed Gross separately receives the full Promotion Total
# exactly once (Section 11/14). Keys other than "fixed_gross" match
# COMPONENT_COLUMN_NAMES's keys 1:1, since it's the same six components
# on both the read (Promotion file) and write (Master/Monthly) side. If a
# target cell already holds a formula it is left untouched (Section 18) --
# see _apply_component().
TARGET_COLUMN_NAMES = {
    "fixed_gross": "Fixed Gross",
    "basic": "Fixed Basic 51%",
    "hra": "Fixed HRA",
    "conveyance": "Conveyance",
    "sodexo": "Fixed Sodexo",
    "other": "Fixed Other Allowance",
    "special": "Fixed Special Allowance",
}

# The Monthly Wage Sheet's real template does not reuse Master's "Fixed
# Basic 51%"/"Fixed HRA"/"Conveyance" column names for these three
# components -- it carries its own statutory-breakdown columns instead
# ("Basic Pay", "House Rent Allowance (HRA)", "Conveyance Allowance"),
# which is also what Inclusion Total/Exclusion Total and the Wage Sheet's
# own HRA/Basic display fields are actually built from. increment_4.py
# already established this exact Master-vs-Monthly naming split for the
# same three fields (see its MONTHLY_COLUMN_NAMES) -- this mirrors it so
# Promotion resolves the real Monthly columns instead of silently finding
# no column at all (get_col()/_find_dataframe_column() do exact-name
# matching, not fuzzy aliasing, so "Fixed HRA" simply never matches
# "House Rent Allowance (HRA)"). Sodexo/Other/Special/Fixed Gross use the
# identical name in both files, so only basic/hra/conveyance differ here.
MONTHLY_TARGET_COLUMN_NAMES = dict(TARGET_COLUMN_NAMES, **{
    "basic": "Basic Pay",
    "hra": "House Rent Allowance (HRA)",
    "conveyance": "Conveyance Allowance",
})

# The six components summed (Operation B, Section 3/12/16/17). Always the
# raw total from the Promotion input file -- never recalculated from the
# now-updated salary components above. Separate from any existing
# "Increment Amount" column (Section 21).
PROMOTION_AMOUNT_COLUMN = "Promotion Amount"

# The Promotion input file's OWN "Fixed Gross" column -- read as a plain
# value, completely separate from promotion_total (the sum of the six
# components above). When the Promotion file provides this column with a
# non-blank value for a row, that raw value -- not a recalculation -- is
# what "Promotion Amount" (PROMOTION_AMOUNT_COLUMN) is populated with on
# Master/Monthly/the Wage Sheet (see the "promotion_amount" field
# _load_promotion_rows() below adds to each row, and load_promotion_map()
# further down). This is intentionally independent of promotion_total,
# which keeps meaning exactly what it always has (the sum of the six
# components) for every existing use of that field (Fixed Gross delta,
# Inclusion/Exclusion Total sync, etc.) -- nothing about promotion_total
# itself changes.
PROMOTION_INPUT_FIXED_GROSS_COLUMN = "Fixed Gross"


def _safe_assign(df, idx, col, value):
    """Assign `value` into a DataFrame cell, widening the column's dtype
    first if it can't hold it.

    Master columns like "Employee Name"/"Branch"/"Designation" are text,
    but a column such as "Experience" or "Category" can come back from
    parquet as a numeric (often pandas nullable "Int64"/"Float64") dtype
    if every existing value happened to look numeric. Promotion info
    values are always read as text (see _load_promotion_rows), so a plain
    `.at[idx, col] = value` raises `Invalid value '8' for dtype 'Int64'`
    the moment a Promotion row's value doesn't fit that inferred dtype.
    Widening the column to a generic "object" dtype on the first such
    failure -- once, for the whole column -- fixes this without forcing
    every Master column to always be text up front."""
    try:
        df.at[idx, col] = value
    except (TypeError, ValueError):
        df[col] = df[col].astype(object)
        df.at[idx, col] = value


def _is_formula_cell(cell):
    """True if an openpyxl cell (loaded with data_only=False) holds a formula."""
    value = cell.value
    return isinstance(value, str) and value.strip().startswith("=")


def _find_data_worksheet(wb):
    """Return the first worksheet with a 'Code' header, falling back to active."""
    for ws in wb.worksheets:
        if get_col(header_map(ws), "Code") is not None:
            return ws
    return wb.active


def _resolve_cell_raw(ws_formulas, ws_values, row, col):
    """Return a cell's plain value, resolving a FORMULA cell (e.g. a
    Promotion file whose "Fixed Gross" column is "=SUM(...)" over the same
    row's other components, rather than a hard-coded number) to its
    last-saved CACHED result via a data_only=True copy of the same
    workbook -- openpyxl's normal data_only=False load never evaluates a
    formula itself, it only ever returns the formula text.

    Returns None if the formula has never actually been calculated/cached
    (e.g. the file was produced by a script that never opened it in real
    Excel), which callers already treat exactly like a genuinely blank
    cell -- so this never raises "Invalid numeric value" for a formula
    cell the way passing the raw formula text straight to
    _parse_component_number() would."""
    raw = ws_formulas.cell(row, col).value
    if isinstance(raw, str) and raw.strip().startswith("="):
        return ws_values.cell(row, col).value
    return raw


def _load_promotion_rows(promotion_file_content):
    """Parse every employee row out of the Promotion workbook.

    Returns a list of dicts: {code, info, components, promotion_total,
    promotion_amount}. Raises ValueError if the Promotion file has no Code
    column, or if a component value is present but not numeric
    (identifying the employee Code, the component name, and the invalid
    value, per spec).
    """
    if not promotion_file_content:
        raise ValueError("Promotion file was not uploaded.")

    wb = openpyxl.load_workbook(io.BytesIO(promotion_file_content), data_only=False, keep_links=True)
    ws = _find_data_worksheet(wb)

    # A second, data_only=True copy of the exact same bytes -- consulted
    # only when a cell in `ws` turns out to be a formula (see
    # _resolve_cell_raw() above), e.g. a "Fixed Gross" column that is
    # "=SUM(...)" of the row's other Promotion components rather than a
    # plain number. A Promotion file with no formulas at all never touches
    # this second workbook.
    wb_values = openpyxl.load_workbook(io.BytesIO(promotion_file_content), data_only=True, keep_links=True)
    ws_values = wb_values[ws.title] if ws.title in wb_values.sheetnames else wb_values.active

    headers = header_map(ws)
    code_col = get_col(headers, "Code")
    if code_col is None:
        raise ValueError("Promotion Excel does not contain Code.")

    info_cols = {key: get_col(headers, name) for key, name in INFO_COLUMN_NAMES.items()}
    component_cols = {key: get_col(headers, name) for key, name in COMPONENT_COLUMN_NAMES.items()}
    fixed_gross_input_col = get_col(headers, PROMOTION_INPUT_FIXED_GROSS_COLUMN)

    rows = []
    for r in range(2, ws.max_row + 1):
        code = clean_code(_resolve_cell_raw(ws, ws_values, r, code_col))
        if not code:
            continue

        info = {}
        for key, col in info_cols.items():
            if col is None:
                continue
            raw = _resolve_cell_raw(ws, ws_values, r, col)
            if raw is None:
                continue
            text = str(raw).strip()
            if text == "":
                continue
            info[key] = text

        components = {}
        for key, col in component_cols.items():
            if col is None:
                components[key] = 0.0
                continue
            raw = _resolve_cell_raw(ws, ws_values, r, col)
            if raw is None or str(raw).strip() == "":
                components[key] = 0.0
                continue
            try:
                components[key] = _parse_component_number(raw)
            except (TypeError, ValueError):
                header_name = COMPONENT_COLUMN_NAMES[key]
                raise ValueError(
                    f"Invalid numeric value for employee '{code}', "
                    f"component '{header_name}': {raw!r}"
                )

        promotion_total = sum(components.values())

        # Section 24: validate promotion_total == sum of the six
        # components before it is trusted anywhere downstream. Computed
        # this exact way one line above, so this should never actually
        # fire -- it exists so a future edit that accidentally derives
        # promotion_total some other way (e.g. from a modified salary
        # value) is caught immediately instead of silently producing
        # incorrect payroll data. Unrelated to promotion_amount below.
        expected_total = sum(components.values())
        if abs(promotion_total - expected_total) > 0.01:
            raise ValueError(
                f"Promotion Amount validation failed for employee '{code}': "
                f"Promotion Amount ({promotion_total}) does not equal the sum "
                f"of the six Promotion components ({expected_total})."
            )

        # "Promotion Amount" (the Master/Monthly/Wage Sheet column) comes
        # directly from the Promotion input file's OWN "Fixed Gross" cell
        # for this row, when the file actually provides one -- never
        # recalculated in that case. Only falls back to promotion_total
        # (the sum of the six components, the existing behaviour) when the
        # Promotion file has no "Fixed Gross" column, or leaves it blank
        # for this row.
        promotion_amount = promotion_total
        if fixed_gross_input_col is not None:
            raw_fixed_gross = _resolve_cell_raw(ws, ws_values, r, fixed_gross_input_col)
            if raw_fixed_gross is not None and str(raw_fixed_gross).strip() != "":
                try:
                    promotion_amount = _parse_component_number(raw_fixed_gross)
                except (TypeError, ValueError):
                    raise ValueError(
                        f"Invalid numeric value for employee '{code}', "
                        f"column '{PROMOTION_INPUT_FIXED_GROSS_COLUMN}': {raw_fixed_gross!r}"
                    )

        rows.append({
            "code": code,
            "info": info,
            "components": components,
            "promotion_total": promotion_total,
            "promotion_amount": promotion_amount,
        })

    if not rows:
        raise ValueError("No Promotion records were found.")

    return rows


def _parse_component_number(raw):
    """Parse a Promotion component cell into a float, tolerating the
    formats a human-edited Excel column commonly holds (Section 33):
    2000, 2000.00, "2,000", "₹2,000", "Rs. 2,000", plain int/float cells.
    Raises ValueError (caller adds employee/column context) if, after
    stripping thousands separators and a leading currency symbol, the
    result still isn't a number -- so a genuinely bad value (e.g. text)
    is still rejected rather than silently coerced to 0."""
    if isinstance(raw, bool):
        raise ValueError(repr(raw))
    if isinstance(raw, (int, float)):
        return float(raw)
    text = str(raw).strip()
    for symbol in ("₹", "Rs.", "Rs", "INR", "$", ","):
        text = text.replace(symbol, "")
    text = text.strip()
    return float(text)


def _fixed_gross_delta(promotion_total, components, other_allowance_is_formula):
    """Amount added onto the "Fixed Gross" cell for one employee (Section
    6/14) -- normally the full Promotion Total, EXCEPT when
    `other_allowance_is_formula` is True, in which case it is the
    Promotion Total minus the Fixed Special Allowance increment.

    That exception exists for one specific, confirmed situation (verified
    against the real Master template, Sample/Updated Master File (1).xlsx):
    its "Fixed Gross" header is duplicated on the sheet -- one hardcoded
    input cell (which Basic/HRA/Conveyance's percentage formulas are built
    on) and, several columns later, a second cell that is a SUM formula
    over all six components and is what EPF/ESI/Gratuity/Bonus/CTC
    actually read. In between, "Fixed Other Allowance" is itself a
    formula equal to Fixed Gross - (Basic+HRA+Conveyance+Sodexo) -- a
    remainder that automatically absorbs exactly those four increments
    once Fixed Gross grows, so folding them into the amount added to
    Fixed Gross is correct there and does not double count them. Fixed
    Special Allowance is the one component that remainder formula does
    NOT net back out of Fixed Gross (the downstream SUM reduces
    algebraically to Fixed Gross + Fixed Special Allowance) -- so on a
    workbook with that exact remainder-formula structure, folding
    Special's increment into Fixed Gross too, on top of the separate
    direct increment Operation A already applies to its own cell, would
    double count it.

    That mechanism only exists when "Fixed Other Allowance" is truly a
    live formula performing that exact netting -- so this must NOT
    subtract Special whenever that isn't confirmed:
      - On a workbook where Fixed Other Allowance is hardcoded (no
        remainder formula), there is nothing to net Special back out of
        Fixed Gross, so it must receive its full share of the Promotion
        Total like every other component -- subtracting it here would
        instead make Fixed Gross UNDER-count by exactly Special's
        increment (confirmed: an all-hardcoded employee ended up with
        Fixed Gross 600 short of the sum of its own freshly-updated six
        components, for a 600 Special increment).
      - The live app's canonical Master is a parquet-backed DataFrame
        with NO live formulas at all -- the original Master Excel file
        (remainder formula included) is discarded right after upload
        (see this module's own docstring) -- so that remainder-absorption
        can never actually happen there, regardless of what the
        originally-uploaded Excel file's formulas looked like.
        _apply_promotion_map_to_dataframe() below always passes False for
        exactly this reason.

    The displayed Promotion Amount/Promotion Total (Section 3/16/17) is
    unaffected either way -- entry["promotion_total"] itself is never
    changed, only the amount actually added to Fixed Gross.
    """
    if other_allowance_is_formula:
        return promotion_total - components["special"]
    return promotion_total


def _apply_component(ws, row, col, delta, code, label):
    """Add `delta` onto a target cell's existing value, unless it holds a
    formula -- in which case the formula is preserved untouched."""
    if not col:
        return
    cell = ws.cell(row, col)
    if _is_formula_cell(cell):
        print(f"Promotion DEBUG: {code} | {label}: formula {cell.value!r} preserved (Promotion increment {delta} feeds into it via its own input cells, not written directly)", file=sys.stderr)
        return
    existing = number(cell.value)
    updated = existing + delta
    cell.value = updated
    print(f"Promotion DEBUG: {code} | {label}: {existing} + {delta} = {updated}", file=sys.stderr)


def _ensure_promotion_amount_column(ws, headers):
    """Find (or create) the "Promotion Amount" column on `ws`, and make
    sure every existing data row has a numeric value in it rather than a
    blank cell (Section 3/16/17: employees not in the Promotion file get
    0, never a blank). Returns the column index."""
    col = get_col(headers, PROMOTION_AMOUNT_COLUMN)
    if col is None:
        col = ws.max_column + 1
        ws.cell(1, col).value = PROMOTION_AMOUNT_COLUMN

    for r in range(2, ws.max_row + 1):
        cell = ws.cell(r, col)
        if cell.value is None or (isinstance(cell.value, str) and cell.value.strip() == ""):
            cell.value = 0

    return col


# The six salary components that each receive their own Promotion
# increment directly (Operation A) -- everything in TARGET_COLUMN_NAMES
# except "fixed_gross", which is handled separately since it receives the
# full Promotion Total rather than one component's increment.
_DIRECT_UPDATE_COMPONENT_KEYS = ("basic", "hra", "conveyance", "sodexo", "other", "special")


def _apply_promotion_to_workbook(ws, promotion_rows, file_label, target_column_names=TARGET_COLUMN_NAMES):
    """Shared per-worksheet application of Promotion rows, used by both
    process_master()/process_monthly() and apply_promotion_to_monthly()
    below. `target_column_names` lets Monthly resolve its own statutory
    column names (MONTHLY_TARGET_COLUMN_NAMES) instead of Master's."""
    headers = header_map(ws)
    code_col = get_col(headers, "Code")
    if code_col is None:
        raise ValueError(f"{file_label} does not contain a Code column.")

    info_cols = {key: get_col(headers, name) for key, name in INFO_COLUMN_NAMES.items()}
    target_cols = {key: get_col(headers, name) for key, name in target_column_names.items()}
    promotion_amount_col = _ensure_promotion_amount_column(ws, headers)
    # Optional -- "New Exclusion" (and "New Inclusion") is computed
    # downstream from "Exclusion Total"/"Inclusion Total", not from Fixed
    # HRA/Conveyance/Basic directly (see module_6_pfmode.py's
    # process_payroll_task, which prefers a pre-calculated Exclusion/
    # Inclusion Total over recomputing it from components whenever one is
    # present). Without also bumping these two totals, a promoted
    # employee's HRA/Conveyance/Basic increase from Operation A above
    # would never reach Gross-up/Gross Amount/Net Salary -- this mirrors
    # increment_4.py's own established Inclusion/Exclusion Total sync for
    # the exact same reason.
    inclusion_total_col = get_col(headers, "Inclusion Total")
    exclusion_total_col = get_col(headers, "Exclusion Total")
    code_map = build_code_map(ws)

    updated = 0
    missing = []
    for entry in promotion_rows:
        code = entry["code"]
        row = code_map.get(code)
        if row is None:
            missing.append(code)
            print(f"Promotion {file_label}: Employee {code} not found.", file=sys.stderr)
            continue

        for key, col in info_cols.items():
            if col is None:
                continue
            new_val = entry["info"].get(key)
            if new_val is None or str(new_val).strip() == "":
                continue
            ws.cell(row, col).value = new_val

        promotion_total = entry["promotion_total"]
        components = entry["components"]

        # Fixed Gross receives the Promotion Total exactly once (Section
        # 11/14) -- minus the Special Allowance increment ONLY when this
        # row's own "Fixed Other Allowance" cell is confirmed to be a live
        # formula (see _fixed_gross_delta()'s docstring for why that
        # specific condition, and only that condition, changes the
        # amount).
        other_col = target_cols.get("other")
        other_is_formula = bool(other_col) and _is_formula_cell(ws.cell(row, other_col))
        fixed_gross_delta = _fixed_gross_delta(promotion_total, components, other_is_formula)
        _apply_component(ws, row, target_cols.get("fixed_gross"), fixed_gross_delta, code, "Fixed Gross")

        # Operation A: each of the six components gets its own increment.
        for key in _DIRECT_UPDATE_COMPONENT_KEYS:
            _apply_component(ws, row, target_cols.get(key), components[key], code, target_column_names[key])

        # Keep Inclusion Total / Exclusion Total in sync with the six
        # increments just applied above, so "New Inclusion" / "New
        # Exclusion" (and Gross Amount / Net Salary, computed from them)
        # actually reflect the promotion. Optional -- left alone if the
        # column doesn't exist (and a no-op if the cell is itself a live
        # formula -- _apply_component() preserves it, per Section 7).
        # Matches the real Master/Monthly template's own section layout
        # (verified against Sample/Updated Master File (1).xlsx): its
        # "Other Allowance" -- the field that actually feeds Inclusion
        # Total -- is defined as Fixed Sodexo + Fixed Other Allowance +
        # Fixed Special Allowance combined, so all three belong in
        # Inclusion Total here, not just Basic. Exclusion Total is HRA +
        # Conveyance only, unchanged.
        _apply_component(
            ws, row, inclusion_total_col,
            components["basic"] + components["sodexo"] + components["other"] + components["special"],
            code, "Inclusion Total",
        )
        _apply_component(ws, row, exclusion_total_col, components["hra"] + components["conveyance"], code, "Exclusion Total")

        # Operation B: Promotion Amount is always the raw total from the
        # Promotion file -- never recalculated from the components above.
        ws.cell(row, promotion_amount_col).value = promotion_total

        print(f"Promotion employee matched: {code} | Promotion increment: {promotion_total}", file=sys.stderr)
        updated += 1

    return updated, missing


# --------------------------------------------------------------------------
# File-path / workbook API (Sections 9, 10, 11 of the spec)
# --------------------------------------------------------------------------

def process_master(master_path, promotion_path, output_path):
    """Apply Promotion to a Master Excel workbook on disk, preserving
    formulas. Returns {output_path, employees_processed, employees_updated,
    missing}."""
    if not promotion_path or not os.path.exists(promotion_path):
        raise ValueError("Promotion file was not uploaded.")
    if not master_path or not os.path.exists(master_path):
        raise ValueError("Master file not found.")

    with open(promotion_path, "rb") as fh:
        promotion_rows = _load_promotion_rows(fh.read())
    print(f"Promotion records loaded: {len(promotion_rows)}", file=sys.stderr)

    wb = openpyxl.load_workbook(master_path, data_only=False, keep_links=True)
    ws = _find_data_worksheet(wb)
    print(f"Master workbook opened, sheet={ws.title!r}", file=sys.stderr)

    updated, missing = _apply_promotion_to_workbook(ws, promotion_rows, "Master")
    if updated == 0:
        raise ValueError("Promotion file was processed, but no employee Code matched the Master file.")

    force_recalculation(wb)
    output_dir = os.path.dirname(os.path.abspath(output_path))
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
    wb.save(output_path)
    print(f"Master Promotion processing completed. Employees updated: {updated}", file=sys.stderr)

    return {
        "output_path": output_path,
        "employees_processed": len(promotion_rows),
        "employees_updated": updated,
        "missing": missing,
    }


def process_monthly(monthly_path, promotion_path, output_path):
    """Apply Promotion to a Monthly Wage Sheet Excel workbook on disk,
    preserving formulas. Returns {output_path, employees_processed,
    employees_updated, missing}."""
    if not promotion_path or not os.path.exists(promotion_path):
        raise ValueError("Promotion file was not uploaded.")
    if not monthly_path or not os.path.exists(monthly_path):
        raise ValueError("Monthly file not found.")

    with open(promotion_path, "rb") as fh:
        promotion_rows = _load_promotion_rows(fh.read())
    print(f"Promotion records loaded: {len(promotion_rows)}", file=sys.stderr)

    wb = openpyxl.load_workbook(monthly_path, data_only=False, keep_links=True)
    ws = _find_data_worksheet(wb)
    print(f"Monthly workbook opened, sheet={ws.title!r}", file=sys.stderr)

    updated, missing = _apply_promotion_to_workbook(ws, promotion_rows, "Monthly", MONTHLY_TARGET_COLUMN_NAMES)
    if updated == 0:
        raise ValueError("Promotion file was processed, but no employee Code matched the Monthly file.")

    force_recalculation(wb)
    output_dir = os.path.dirname(os.path.abspath(output_path))
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
    wb.save(output_path)
    print(f"Monthly Promotion processing completed. Employees updated: {updated}", file=sys.stderr)

    return {
        "output_path": output_path,
        "employees_processed": len(promotion_rows),
        "employees_updated": updated,
        "missing": missing,
    }


def process_promotion(master_path, monthly_path, promotion_path, output_folder=None):
    """
    Main integration function (Section 11): validates all three files,
    processes Master then Monthly, and returns the updated file paths and
    processing results:

        {
            "master_path": updated_master_path,
            "monthly_path": updated_monthly_path,
            "master_updated": number_of_master_employees_updated,
            "monthly_updated": number_of_monthly_employees_updated,
        }
    """
    print("Promotion processing started", file=sys.stderr)
    print(f"Promotion file: {promotion_path}", file=sys.stderr)
    print(f"Master file: {master_path}", file=sys.stderr)
    print(f"Monthly file: {monthly_path}", file=sys.stderr)

    if not promotion_path or not os.path.exists(promotion_path):
        raise ValueError("Promotion file was not uploaded.")
    if not master_path or not os.path.exists(master_path):
        raise ValueError("Master file not found.")
    if not monthly_path or not os.path.exists(monthly_path):
        raise ValueError("Monthly file not found.")

    if output_folder:
        os.makedirs(output_folder, exist_ok=True)
        base_dir = output_folder
    else:
        base_dir = os.path.dirname(os.path.abspath(master_path))

    timestamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S_%f")
    updated_master_path = os.path.join(base_dir, f"Updated_Master_Promotion_{timestamp}.xlsx")
    updated_monthly_path = os.path.join(base_dir, f"Updated_Monthly_Promotion_{timestamp}.xlsx")

    master_result = process_master(master_path, promotion_path, updated_master_path)
    print("Master Promotion processing completed", file=sys.stderr)

    monthly_result = process_monthly(monthly_path, promotion_path, updated_monthly_path)
    print("Monthly Promotion processing completed", file=sys.stderr)

    print("Promotion processing completed successfully", file=sys.stderr)

    return {
        "master_path": updated_master_path,
        "monthly_path": updated_monthly_path,
        "master_updated": master_result["employees_updated"],
        "monthly_updated": monthly_result["employees_updated"],
    }


# --------------------------------------------------------------------------
# DataFrame / bytes adapters -- used by Modules/module_4_monthlques.py
# --------------------------------------------------------------------------

def _apply_promotion_map_to_dataframe(df, code_column, promotion_map, label, target_column_names=TARGET_COLUMN_NAMES):
    """Shared per-employee DataFrame mutation for an already-built
    promotion_map (code -> {info, components, promotion_total}), used by
    both process_promotion_master() (which builds promotion_map fresh
    from the Promotion file, against the Master DataFrame) and
    apply_promotion_to_monthly_df() (which applies an already-built
    promotion_map to a different, already-flattened DataFrame, so it
    passes MONTHLY_TARGET_COLUMN_NAMES since that DataFrame carries
    Monthly's own column names, not Master's -- see the module docstring
    note next to MONTHLY_TARGET_COLUMN_NAMES). Same six-component + Fixed
    Gross + Promotion Amount rules as _apply_promotion_to_workbook(), just
    against a DataFrame instead of an openpyxl worksheet (no formulas to
    preserve at this stage).

    Returns (updated_df, updated_count, missing_codes).
    """
    info_columns = {key: _find_dataframe_column(df.columns, name) for key, name in INFO_COLUMN_NAMES.items()}
    target_columns = {key: _find_dataframe_column(df.columns, name, 0) for key, name in target_column_names.items()}
    # Optional -- see the matching comment in _apply_promotion_to_workbook()
    # for why Inclusion Total / Exclusion Total need to move in step with
    # the Basic / HRA+Conveyance increments (module_6_pfmode.py's
    # process_payroll_task prefers a pre-calculated Exclusion/Inclusion
    # Total over recomputing it from components, so "New Exclusion" /
    # "New Inclusion" would otherwise never reflect the promotion).
    inclusion_total_col = _find_dataframe_column(df.columns, "Inclusion Total")
    exclusion_total_col = _find_dataframe_column(df.columns, "Exclusion Total")

    updated_df = df.copy()
    for col in [c for c in target_columns.values() if c] + [c for c in (inclusion_total_col, exclusion_total_col) if c]:
        updated_df[col] = pd.to_numeric(updated_df[col], errors="coerce").fillna(0.0)

    # Promotion Amount (Operation B): create if missing, defaulting every
    # employee to 0 (Section 3/16/17) -- overwritten below only for
    # matched employees.
    promotion_amount_col = _find_dataframe_column(updated_df.columns, PROMOTION_AMOUNT_COLUMN)
    if promotion_amount_col is None:
        promotion_amount_col = PROMOTION_AMOUNT_COLUMN
        updated_df[promotion_amount_col] = 0.0
    else:
        updated_df[promotion_amount_col] = pd.to_numeric(updated_df[promotion_amount_col], errors="coerce").fillna(0.0)

    code_series = updated_df[code_column].astype(str).str.strip().str.upper()

    updated_count = 0
    missing_codes = []

    for code, entry in promotion_map.items():
        matches = updated_df.index[code_series == code]
        if len(matches) == 0:
            missing_codes.append(code)
            print(f"Promotion {label}: Employee {code} not found.", file=sys.stderr)
            continue

        idx = matches[0]

        for key, col in info_columns.items():
            if col is None:
                continue
            new_val = entry["info"].get(key)
            if new_val is None or str(new_val).strip() == "":
                continue
            _safe_assign(updated_df, idx, col, new_val)

        promotion_total = entry["promotion_total"]
        components = entry["components"]

        # Fixed Gross receives the full Promotion Total exactly once
        # (Section 11/14) -- always the full amount here, never minus
        # Special Allowance's increment: this DataFrame is the live app's
        # parquet-backed Master with no live formulas at all (see this
        # module's own docstring), so the one specific situation where
        # Special must be excluded (see _fixed_gross_delta()'s docstring)
        # can never apply to it -- passing False is what keeps this in
        # sync with that.
        fixed_gross_col = target_columns.get("fixed_gross")
        if fixed_gross_col:
            existing_fixed_gross = float(updated_df.at[idx, fixed_gross_col])
            new_fixed_gross = existing_fixed_gross + _fixed_gross_delta(promotion_total, components, other_allowance_is_formula=False)
            updated_df.at[idx, fixed_gross_col] = new_fixed_gross
            print(f"Promotion DEBUG: {code} | {label} Fixed Gross: {existing_fixed_gross} -> {new_fixed_gross}", file=sys.stderr)

        # Operation A: each of the six components gets its own increment.
        for key in _DIRECT_UPDATE_COMPONENT_KEYS:
            col = target_columns.get(key)
            if col:
                existing = float(updated_df.at[idx, col])
                updated = existing + components[key]
                updated_df.at[idx, col] = updated
                print(f"Promotion DEBUG: {code} | {label} {target_columns[key]}: {existing} + {components[key]} = {updated}", file=sys.stderr)

        # Keep Inclusion Total / Exclusion Total in sync (see comment above
        # _apply_promotion_to_workbook()'s matching lines for why Sodexo/
        # Other/Special belong in Inclusion Total too, not just Basic).
        if inclusion_total_col:
            updated_df.at[idx, inclusion_total_col] = float(updated_df.at[idx, inclusion_total_col]) + (
                components["basic"] + components["sodexo"] + components["other"] + components["special"]
            )
        if exclusion_total_col:
            updated_df.at[idx, exclusion_total_col] = float(updated_df.at[idx, exclusion_total_col]) + components["hra"] + components["conveyance"]

        # Operation B: Promotion Amount is always the raw total from the
        # Promotion file -- never recalculated from the components above.
        updated_df.at[idx, promotion_amount_col] = promotion_total

        print(f"Promotion employee matched: {code} | Promotion increment: {promotion_total}", file=sys.stderr)
        updated_count += 1

    return updated_df, updated_count, missing_codes


def process_promotion_master(promotion_file_content, master_df, code_column):
    """
    OLDER design -- NOT used by the live app's Page 4/Page 7 flow any more
    (see module docstring); Page 4 Continue now calls load_promotion_map()
    instead, which never touches Master. Kept for the standalone desktop
    tool and any other direct caller that still wants Promotion written
    into Master.

    Apply Promotion to the Master DataFrame and build the promotion_map
    that will later be applied to the Monthly Wage Sheet by
    apply_promotion_to_monthly().

    The live app's canonical Master is a parquet-backed pandas DataFrame
    with no live formulas (see module docstring), so this updates the
    DataFrame directly instead of via openpyxl. `code_column` is the
    employee-code column name in master_df, already resolved by the
    caller (e.g. via select_best_id_column()/POSSIBLE_ID_COLS).

    Returns a dict with: updated_master_df, promotion_map, report_rows,
    missing_rows, employees_processed, employees_matched,
    missing_employee_records.
    """
    print("Promotion processing started (Master phase)", file=sys.stderr)

    if not promotion_file_content:
        raise ValueError("Promotion file was not uploaded.")
    if master_df is None or master_df.empty:
        raise ValueError("Master file not found.")
    if not code_column or code_column not in master_df.columns:
        raise ValueError("Could not find Employee Code column in Master file.")

    promotion_rows = _load_promotion_rows(promotion_file_content)
    print(f"Promotion records loaded: {len(promotion_rows)}", file=sys.stderr)

    promotion_map_all = {
        entry["code"]: {"info": entry["info"], "components": entry["components"], "promotion_total": entry["promotion_total"]}
        for entry in promotion_rows
    }

    updated_master_df, matched_count, missing_codes = _apply_promotion_map_to_dataframe(
        master_df, code_column, promotion_map_all, "Master"
    )

    if matched_count == 0:
        raise ValueError("Promotion file was processed, but no employee Code matched the Master file.")

    missing_code_set = set(missing_codes)
    promotion_map = {code: entry for code, entry in promotion_map_all.items() if code not in missing_code_set}
    missing_rows = [[code, "Master"] for code in missing_codes]
    report_rows = [[code, entry["promotion_total"], "YES"] for code, entry in promotion_map.items()]

    print(f"Master Promotion Amount updated for {len(promotion_map)} employee(s)", file=sys.stderr)

    return {
        "updated_master_df": updated_master_df,
        "promotion_map": promotion_map,
        "report_rows": report_rows,
        "missing_rows": missing_rows,
        "employees_processed": len(promotion_rows),
        "employees_matched": len(promotion_map),
        "missing_employee_records": len(missing_rows),
    }


def load_promotion_map(promotion_file_content):
    """
    Page 4 Continue, add-only-at-Monthly-upload flow: parse/validate every
    employee row in the Promotion file and return a plain
    code -> component-increment map. This is the ONLY business logic Page
    4's Continue runs against the Promotion file itself -- it does NOT
    read or derive anything from the Master file. (The caller separately
    writes this map's `promotion_amount` into a new, dedicated "Promotion
    Amount" column on Master, purely for visibility -- see
    add_promotion_amount_to_master_df() below -- but that is bookkeeping
    on Master's side, not something this function does or needs.)

    Returns (promotion_map, employees_processed):
        promotion_map[code] = {
            "basic": .., "hra": .., "conveyance": .., "sodexo": ..,
            "other": .., "special": ..,
            "promotion_total": ..,   # sum of the six components above (unchanged, existing meaning)
            "promotion_amount": ..,  # the Promotion input file's own "Fixed Gross" value (falls back
                                     # to promotion_total only when the file has no such column/value)
        }
        employees_processed = total rows found in the Promotion file
        (== len(promotion_map), since every row with a Code is kept; see
        _load_promotion_rows()).

    The Monthly Wage Sheet does not exist yet at this point in the wizard,
    so nothing here needs it -- `promotion_map` is applied later, once
    Monthly is uploaded, by apply_promotion_to_monthly_df() below.
    """
    promotion_rows = _load_promotion_rows(promotion_file_content)
    promotion_map = {
        entry["code"]: dict(
            entry["components"],
            promotion_total=entry["promotion_total"],
            promotion_amount=entry["promotion_amount"],
        )
        for entry in promotion_rows
    }
    return promotion_map, len(promotion_rows)


def add_promotion_amount_to_master_df(master_df, code_column, promotion_map):
    """
    Add a NEW "Promotion Amount" column to the Master DataFrame (creating
    it if missing) containing each matched employee's `promotion_amount`
    -- the Promotion input file's own "Fixed Gross" value (see
    _load_promotion_rows()/load_promotion_map()) -- and ONLY that column.
    No other Master column (Fixed Basic 51% / Fixed HRA / Conveyance /
    Fixed Sodexo / Fixed Other Allowance / Fixed Special Allowance / Fixed
    Gross / Inclusion Total / Exclusion Total / etc.) is read or modified,
    and no column literally named "Fixed Gross" is ever created here.

    This is a deliberate, narrow exception to "Promotion never touches
    Master" for the live Page 4 -> Page 7 -> Wage Sheet flow: this value
    is recorded on Master purely for visibility/audit (so it is visible
    next to an employee's Master record), while the actual salary
    combination that reaches the Wage Sheet still happens exclusively at
    Page 7 (apply_promotion_to_monthly_df() above), against Monthly's own
    values -- never derived from, or copied back into, this Master column.

    Every employee not present in promotion_map gets 0 (never blank,
    never left over from a previous run) -- matching Operation B's
    existing "never blank" rule used everywhere else in this module.

    Returns (updated_master_df, matched_count, missing_codes).
    """
    if master_df is None or master_df.empty:
        raise ValueError("Master file not found.")
    if not code_column or code_column not in master_df.columns:
        raise ValueError("Could not find Employee Code column in Master file.")

    updated_df = master_df.copy()
    promotion_amount_col = _find_dataframe_column(updated_df.columns, PROMOTION_AMOUNT_COLUMN)
    if promotion_amount_col is None:
        promotion_amount_col = PROMOTION_AMOUNT_COLUMN
        updated_df[promotion_amount_col] = 0.0
    else:
        updated_df[promotion_amount_col] = pd.to_numeric(updated_df[promotion_amount_col], errors="coerce").fillna(0.0)

    code_series = updated_df[code_column].astype(str).str.strip().str.upper()

    matched_count = 0
    missing_codes = []
    for code, entry in promotion_map.items():
        matches = updated_df.index[code_series == code]
        if len(matches) == 0:
            missing_codes.append(code)
            print(f"Promotion Amount Master: Employee {code} not found.", file=sys.stderr)
            continue
        idx = matches[0]
        promotion_amount = float(entry.get("promotion_amount", entry.get("promotion_total", 0.0)) or 0.0)
        _safe_assign(updated_df, idx, promotion_amount_col, promotion_amount)
        matched_count += 1

    return updated_df, matched_count, missing_codes


def apply_promotion_to_monthly_df(promotion_map, monthly_df, code_column):
    """
    Add a previously parsed promotion_map (from load_promotion_map(), Page 4
    Continue) directly onto an already-parsed Monthly/payroll DataFrame --
    i.e. AFTER lop_processing_with_validation.read_attendance_dataframe()
    (via excel_formula_recalc.py) has already resolved every Excel formula
    into a plain number. Used by Modules/module_4_monthlques.py's
    upload_monthly_file() (Page 7 Continue) right after monthly_df is
    built, and by Modules/module_8_runpayroll.py's fallback-rebuild and
    cached-monthly-data paths for the same step.

    Required behaviour for this flow (Promotion must never touch Master --
    it is combined with Monthly's own values, once, and that combined
    value is what the existing payroll calculation and Wage Sheet use):

        Final Basic             = Monthly Basic             + Promotion Basic
        Final HRA               = Monthly HRA               + Promotion HRA
        Final Sodexo            = Monthly Sodexo             + Promotion Sodexo
        Final Other Allowance   = Monthly Other Allowance    + Promotion Other Allowance
        Final Special Allowance = Monthly Special Allowance  + Promotion Special Allowance
        Final Conveyance        = Monthly Conveyance         + Promotion Conveyance
            (0 increment if the Promotion file had no Conveyance column)

    This is a plain, literal add onto `monthly_df`'s own columns -- NOT the
    Fixed-Gross-delta cascade _apply_promotion_map_to_dataframe() above
    uses for the Master DataFrame. That cascade only works there because
    the live Master DataFrame has no formulas at all; the real Monthly
    Wage Sheet template derives Basic Pay / HRA / Conveyance Allowance /
    Fixed Other Allowance from Fixed Gross via live Excel formulas (see
    excel_formula_recalc.py's module docstring), which get re-derived from
    their own formula text every time the workbook is parsed into a
    DataFrame -- so writing into those cells directly, or boosting Fixed
    Gross and hoping the formulas cascade the right literal amount through,
    either gets silently overwritten again or moves Basic/HRA by a
    percentage of the boost rather than by the Promotion file's own
    component figure. Doing the add here, once `monthly_df` already has
    every one of these as a plain float, avoids both problems.

    "Inclusion Total"/"Exclusion Total" (whichever exist) are bumped by the
    same split already established above for the Master-side functions --
    Sodexo/Other/Special feed "Other Allowance", which is what Inclusion
    Total sums in the real template; HRA and Conveyance feed Exclusion
    Total (see _apply_promotion_to_workbook()'s own comment for why) -- so
    PF/Gross/Net Salary, computed downstream from these two totals by
    Modules/module_6_pfmode.calculate_payroll_components(), reflect the
    promotion too, without this function recomputing Gross/PF/Net Salary
    itself.

    Fixed Gross is deliberately left untouched: this flow never
    reconstructs/rebalances it from the six components, it only combines
    each Monthly component with its own Promotion increment.

    A "Promotion Amount" column is written with the Promotion Total
    (Operation B, matching the Master-side functions above, for Wage Sheet
    display -- see module_9_download.py) -- 0 for every employee not in
    promotion_map. This also doubles as this row's "already promoted"
    marker for Modules/module_8_runpayroll.py's own Master-freshness sync,
    which must never re-overwrite an already-promoted row's combined
    values with Master's un-promoted baseline (Master is never updated by
    Promotion any more).

    Returns (updated_df, updated_count, missing_codes).
    """
    print("Promotion processing started (Monthly phase -- add Promotion onto Monthly's own values)", file=sys.stderr)

    if monthly_df is None or monthly_df.empty:
        raise ValueError("Monthly file not found.")
    if not code_column or code_column not in monthly_df.columns:
        raise ValueError("Could not find Employee Code column in Monthly data.")
    if not promotion_map:
        raise ValueError("No pending Promotion data to apply.")

    target_columns = {
        key: _find_dataframe_column(monthly_df.columns, name)
        for key, name in MONTHLY_TARGET_COLUMN_NAMES.items()
        if key != "fixed_gross"
    }
    inclusion_total_col = _find_dataframe_column(monthly_df.columns, "Inclusion Total")
    exclusion_total_col = _find_dataframe_column(monthly_df.columns, "Exclusion Total")

    updated_df = monthly_df.copy()
    for col in [c for c in target_columns.values() if c] + [c for c in (inclusion_total_col, exclusion_total_col) if c]:
        updated_df[col] = pd.to_numeric(updated_df[col], errors="coerce").fillna(0.0)

    promotion_amount_col = _find_dataframe_column(updated_df.columns, PROMOTION_AMOUNT_COLUMN)
    if promotion_amount_col is None:
        promotion_amount_col = PROMOTION_AMOUNT_COLUMN
        updated_df[promotion_amount_col] = 0.0
    else:
        updated_df[promotion_amount_col] = pd.to_numeric(updated_df[promotion_amount_col], errors="coerce").fillna(0.0)

    code_series = updated_df[code_column].astype(str).str.strip().str.upper()

    updated_count = 0
    missing_codes = []
    debug_logged = False

    for code, entry in promotion_map.items():
        matches = updated_df.index[code_series == code]
        if len(matches) == 0:
            missing_codes.append(code)
            print(f"Promotion Monthly: Employee {code} not found.", file=sys.stderr)
            continue

        idx = matches[0]
        components = {key: float(entry.get(key, 0.0) or 0.0) for key in _DIRECT_UPDATE_COMPONENT_KEYS}
        promotion_total = float(entry.get("promotion_total", sum(components.values())))
        # "Promotion Amount" (written below) comes from the Promotion
        # input file's own "Fixed Gross" value -- see
        # _load_promotion_rows()/load_promotion_map() -- falling back to
        # promotion_total only when the Promotion file had no such value.
        promotion_amount = float(entry.get("promotion_amount", promotion_total))

        monthly_before = {
            key: float(updated_df.at[idx, col]) if col else 0.0
            for key, col in target_columns.items()
        }

        for key, col in target_columns.items():
            if not col:
                continue
            updated_df.at[idx, col] = monthly_before[key] + components[key]

        if inclusion_total_col:
            updated_df.at[idx, inclusion_total_col] = float(updated_df.at[idx, inclusion_total_col]) + (
                components["basic"] + components["sodexo"] + components["other"] + components["special"]
            )
        if exclusion_total_col:
            updated_df.at[idx, exclusion_total_col] = float(updated_df.at[idx, exclusion_total_col]) + components["hra"] + components["conveyance"]

        # Operation B: Promotion Amount is the Promotion input file's own
        # "Fixed Gross" value (promotion_amount) -- never recalculated
        # from the six components above when the file actually provides
        # one.
        updated_df.at[idx, promotion_amount_col] = promotion_amount

        # CRITICAL DEBUGGING: trace one employee's complete Promotion ->
        # Monthly -> Combined flow, so a mismatch against the Wage Sheet's
        # own numbers can be diagnosed from these four lines alone.
        if not debug_logged:
            debug_logged = True
            print(
                f"Promotion DEBUG ({code}) Promotion input: "
                f"Basic={components['basic']}, HRA={components['hra']}, "
                f"Sodexo={components['sodexo']}, Other Allowance={components['other']}, "
                f"Special Allowance={components['special']}", file=sys.stderr,
            )
            print(
                f"Promotion DEBUG ({code}) Monthly before Promotion: "
                f"Basic={monthly_before.get('basic')}, HRA={monthly_before.get('hra')}, "
                f"Sodexo={monthly_before.get('sodexo')}, Other Allowance={monthly_before.get('other')}, "
                f"Special Allowance={monthly_before.get('special')}", file=sys.stderr,
            )
            print(
                f"Promotion DEBUG ({code}) Combined (Monthly + Promotion): "
                f"Basic={updated_df.at[idx, target_columns['basic']] if target_columns.get('basic') else None}, "
                f"HRA={updated_df.at[idx, target_columns['hra']] if target_columns.get('hra') else None}, "
                f"Sodexo={updated_df.at[idx, target_columns['sodexo']] if target_columns.get('sodexo') else None}, "
                f"Other Allowance={updated_df.at[idx, target_columns['other']] if target_columns.get('other') else None}, "
                f"Special Allowance={updated_df.at[idx, target_columns['special']] if target_columns.get('special') else None}",
                file=sys.stderr,
            )
            print(
                f"Promotion DEBUG ({code}) Promotion Amount (from Promotion input's own "
                f"'Fixed Gross'; falls back to the six-component sum only if absent): {promotion_amount}",
                file=sys.stderr,
            )

        print(f"Promotion employee matched: {code} | Promotion Amount: {promotion_amount}", file=sys.stderr)
        updated_count += 1

    if updated_count == 0:
        raise ValueError(
            "Promotion data was pending, but no employee Code matched the Monthly payroll data.\n\n"
            f"Pending Promotion Codes: {list(promotion_map.keys())}"
        )

    print(f"Monthly Promotion processing completed ({updated_count} employee(s) updated, add-only Monthly+Promotion flow)", file=sys.stderr)

    return updated_df, updated_count, missing_codes


def apply_promotion_to_monthly(monthly_file_content, promotion_map):
    """
    Apply a previously computed promotion_map (from process_promotion_master)
    to a Monthly Wage Sheet workbook (Phase 2, Monthly upload step),
    preserving every existing formula it does not explicitly touch.

    Returns (updated_monthly_bytes, updated_count, missing_codes).
    """
    print("Promotion processing started (Monthly phase)", file=sys.stderr)

    if not monthly_file_content:
        raise ValueError("Monthly file not found.")
    if not promotion_map:
        raise ValueError("No pending Promotion data to apply.")

    monthly_wb = openpyxl.load_workbook(io.BytesIO(monthly_file_content), data_only=False, keep_links=True)
    monthly_ws = _find_data_worksheet(monthly_wb)
    print(f"Monthly workbook opened, sheet={monthly_ws.title!r}", file=sys.stderr)

    # Reuse the exact same per-worksheet logic as process_master()/
    # process_monthly() (all six components + Fixed Gross + Promotion
    # Amount) -- promotion_map's per-employee shape (info/components/
    # promotion_total) already matches what _apply_promotion_to_workbook()
    # expects from a promotion_rows entry, it's just keyed by code here.
    promotion_rows_from_map = [
        {"code": code, "info": entry["info"], "components": entry["components"], "promotion_total": entry["promotion_total"]}
        for code, entry in promotion_map.items()
    ]
    updated_count, missing_codes = _apply_promotion_to_workbook(monthly_ws, promotion_rows_from_map, "Monthly", MONTHLY_TARGET_COLUMN_NAMES)

    if updated_count == 0:
        raise ValueError(
            "Promotion data was pending, but no employee Code matched the Monthly file.\n\n"
            f"Pending Promotion Codes: {list(promotion_map.keys())}"
        )

    # Loaded and saved with data_only=False throughout (unlike
    # increment_4.py's Monthly phase), so every formula this function does
    # not explicitly overwrite is written back as a live formula, not a
    # frozen cached value -- required by the formula-preservation rules
    # above. force_recalculation() asks Excel to recompute all formulas
    # (including the ones this function touched) the next time the file
    # is opened.
    force_recalculation(monthly_wb)

    output_io = io.BytesIO()
    monthly_wb.save(output_io)
    output_io.seek(0)
    monthly_bytes = output_io.getvalue()
    print(f"Monthly Promotion processing completed ({updated_count} employee(s) updated)", file=sys.stderr)

    return monthly_bytes, updated_count, missing_codes


# --------------------------------------------------------------------------
# Standalone desktop tool (Section 1 of the spec docstring above) -- Tk
# file-picker based, mirrors lop_processing_with_validation.py's
# run_manual_lop_excel_tool()/run_manual_lop_tool.py pattern. This is an
# ADDITION alongside the file-path API (process_master/process_monthly/
# process_promotion) above; it does not change their behavior at all --
# it just wires up interactive file/folder pickers and the literal output
# filenames Section 1 asks for ("Updated_Master_Promotion.xlsx",
# "Updated_Monthly_Promotion.xlsx"), instead of process_promotion()'s own
# timestamped names (kept as-is so any other, non-interactive caller can
# still run twice without one run's output colliding with another's).
# Nothing here is imported or used by the live web app (Modules/*) --
# see run_promotion_tool.py for the standalone launcher.
# --------------------------------------------------------------------------

def run_promotion_excel_tool():
    """Standalone, simplified Promotion tool (Tk file-picker based).

    Prompts for Master Excel, Monthly Excel and Promotion Excel (Section 1),
    then an output folder to save into. Applies Promotion the exact same
    way process_master()/process_monthly() always do -- Code matching,
    increments added onto existing values, Fixed Gross += Promotion Total,
    every existing formula preserved untouched -- and writes:

        Updated_Master_Promotion.xlsx
        Updated_Monthly_Promotion.xlsx

    into the chosen folder. The three original files are only ever opened
    for reading (process_master/process_monthly load each with openpyxl
    and save under these separate names) -- they are never modified or
    overwritten (Section 17). No separate report file is produced
    (Section 1) -- a summary is shown in a completion dialog instead.
    """
    root = Tk()
    root.withdraw()

    master_file = filedialog.askopenfilename(
        title="Select Master Excel", filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    if not master_file:
        raise SystemExit

    monthly_file = filedialog.askopenfilename(
        title="Select Monthly Excel", filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    if not monthly_file:
        raise SystemExit

    promotion_file = filedialog.askopenfilename(
        title="Select Promotion Excel", filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    if not promotion_file:
        raise SystemExit

    output_folder = filedialog.askdirectory(
        title="Select Output Folder (Updated_Master_Promotion.xlsx / Updated_Monthly_Promotion.xlsx will be saved here)"
    )
    if not output_folder:
        output_folder = os.path.dirname(os.path.abspath(master_file))

    updated_master_path = os.path.join(output_folder, "Updated_Master_Promotion.xlsx")
    updated_monthly_path = os.path.join(output_folder, "Updated_Monthly_Promotion.xlsx")

    try:
        master_result = process_master(master_file, promotion_file, updated_master_path)
        monthly_result = process_monthly(monthly_file, promotion_file, updated_monthly_path)
    except ValueError as exc:
        messagebox.showerror("Promotion Failed", str(exc))
        raise SystemExit

    def _line(label, result):
        text = f"{label}: {result['employees_updated']} employee(s) updated"
        if result["missing"]:
            text += f", {len(result['missing'])} Code(s) not found: {', '.join(result['missing'])}"
        return text

    summary = "\n".join([
        "Promotion processing completed successfully.",
        "",
        _line("Master", master_result),
        _line("Monthly", monthly_result),
        "",
        "Saved:",
        updated_master_path,
        updated_monthly_path,
    ])
    print(summary, file=sys.stderr)
    messagebox.showinfo("Completed", summary)
