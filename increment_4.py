"""
increment_4.py

Increment processing for Page 4.

IMPORTANT:
- This module only processes salary Increments (Basic, DA, HRA, Conveyance,
  LTA, Daily Allowance, Other Allowance) and the Fixed Gross / Inclusion /
  Exclusion totals that depend on them.
- It does not modify attendance, LOP, bonus, sales commission, OT, PF, ESI,
  deductions, or any other payroll logic.
- The employee matching helpers below (header_map, get_col, build_code_map,
  force_recalculation) are verbatim copies of the same functions in
  Modules/increment.py — not a rewrite — so employee matching stays
  identical to that already-validated tool. They are duplicated here
  (instead of imported) solely so this module has no dependency on
  Modules/increment.py's top-level `import tkinter`, which would
  otherwise make the whole Flask app fail to start on any host without
  Tk installed, since module_4_monthlques.py imports this module eagerly
  at app startup.
- Every increment is added to the ORIGINAL numeric value read from the
  file (not to a formula string), which is what prevents Basic/HRA from
  being added twice.
- "Increment Amount" is the sum of the increment VALUES read from the
  Increment input file itself (Basic Increment + HRA Increment + DA
  Increment + Conveyance Increment + LTA Increment + Daily Increment +
  Other Increment) -- it does not include any existing/original
  component value. It is the total amount of the raise, not the
  employee's new salary total.
- The increment deltas are also added once onto "Inclusion Total"
  (Basic + DA + Other + LTA + Daily) and "Exclusion Total" (HRA +
  Conveyance), mirroring the real Master/Monthly template's own section
  layout, so that Gross Amount / Net Salary (computed downstream in
  Modules/module_6_pfmode.py from those two totals) actually reflect the
  increment instead of silently ignoring it.

Two-phase design, because the Monthly Wage Sheet is not uploaded until a
later step than the Increment file:

  Phase 1 (Page 4 Continue):
      process_increment_master() applies the increment to the Master
      DataFrame immediately (Master already exists at this point, from
      Step 3) and returns an `increment_map` describing exactly what
      still needs to be applied to the Monthly file once it exists.

      NOTE: the live app's canonical Master is a parquet-backed pandas
      DataFrame with no live formulas (see Modules/module_3_master.py --
      the original uploaded Excel file is discarded after upload; only
      its values are kept), not an Excel workbook. So this operates on
      a DataFrame directly. Fixed Gross is recomputed
      (Basic+HRA+Conveyance+Sodexo+OtherFixed+Special). Inclusion Total /
      Exclusion Total are increased by the same increment deltas that were
      just applied to their component columns (Basic+DA+Other+LTA+Daily ->
      Inclusion Total, HRA+Conveyance -> Exclusion Total), matching the
      real Master template's own section layout, so downstream Gross
      Amount / Net Salary calculations pick up the increment. Both columns
      are optional: if a Master file doesn't have them, they are simply
      left alone (no error).

  Phase 2 (Monthly Excel upload step):
      apply_increment_to_monthly() applies that stored `increment_map` to
      the newly uploaded Monthly workbook. This writes plain computed
      numbers (original + increment), not Excel formulas: the app's own
      pipeline reads raw cell values (openpyxl/pandas), not through a
      running copy of Excel or LibreOffice, so a formula like
      "=10000+1000" left unevaluated would come back as unparseable text
      further downstream -- silently dropping the incremented employee's
      Basic Pay/Fixed Gross from the Wage Sheet whenever LibreOffice
      isn't installed on the host. Writing the already-computed number
      keeps the same "use the original value once" guarantee against
      double-adding, without depending on external recalculation.
"""

import io
import os
import sys
from datetime import datetime, timezone

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter


def header_map(ws):
    """Create: header name -> list of column numbers. Verbatim copy of
    Modules/increment.py's header_map()."""

    result = {}

    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if value is None:
            continue

        key = str(value).strip().lower()
        result.setdefault(key, []).append(col)

    return result


def get_col(headers, name, occurrence=0):
    """Get a column number from the header map. Verbatim copy of
    Modules/increment.py's get_col()."""

    key = name.strip().lower()
    columns = headers.get(key, [])

    if len(columns) <= occurrence:
        return None

    return columns[occurrence]


def clean_code(value):
    if value is None:
        return ""

    return str(value).strip().upper()


def number(value):
    if value is None or value == "":
        return 0

    if isinstance(value, bool):
        return int(value)

    if isinstance(value, (int, float)):
        return value

    try:
        return float(value)
    except Exception:
        return 0


def build_code_map(ws):
    """Verbatim copy of Modules/increment.py's build_code_map()."""

    headers = header_map(ws)
    code_col = get_col(headers, "Code")

    if code_col is None:
        raise ValueError(f"Code column not found in {ws.title}")

    result = {}
    for row in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(row, code_col).value)
        if code:
            result[code] = row

    return result


def force_recalculation(wb):
    """Tell Excel to recalculate formulas. Verbatim copy of
    Modules/increment.py's force_recalculation()."""

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"


REQUIRED_INCREMENT_COLUMNS = [
    "Code",
    "Employee Name",
    "Fixed Basic 51%",
    "Dearness Allowance",
    "Fixed HRA",
    "Conveyance",
    "LTA",
    "Daily Allowance",
    "Other Allowance",
]

# Monthly Wage Sheet column names, matching Modules/increment.py's monthly
# section exactly.
MONTHLY_COLUMN_NAMES = {
    "fixed_gross": "Fixed Gross",
    "sodexo": "Fixed Sodexo",
    "fixed_other": "Fixed Other Allowance",
    "special": "Fixed Special Allowance",
    "basic": "Basic Pay",
    "da": "Dearness Allowance",
    "other": "Other Allowance",
    "lta": "LTA",
    "daily": "Daily Allowance",
    "hra": "House Rent Allowance (HRA)",
    "conveyance": "Conveyance Allowance",
    "inclusion": "Inclusion Total",
    "exclusion": "Exclusion Total",
}

REPORT_HEADERS = [
    "Code",
    "Employee Name",
    "Old Basic",
    "Basic Increment",
    "New Basic",
    "Old HRA",
    "HRA Increment",
    "New HRA",
    "DA Increment",
    "Conveyance Increment",
    "LTA Increment",
    "Daily Increment",
    "Other Increment",
    "Increment Amount",
    "Master Updated",
    "Monthly Updated",
    # Appended (not inserted) so any existing reader that indexes into the
    # first 16 columns is unaffected.
    "New DA",
    "New Conveyance",
    "New LTA",
    "New Daily",
    "New Other",
]


def increment_total(entry):
    """Total Increment Amount for one employee: the sum of the increment
    VALUES read from the Increment input file (Basic + DA + HRA +
    Conveyance + LTA + Daily + Other increments). This is what gets
    written into the Wage Sheet's "Increment Amount" column -- it is the
    size of the raise itself, and must NOT include any existing/original
    component value.

    `entry` is a row from _load_increment_rows() (or the equivalent
    increment_map entry), i.e. the raw increment deltas -- not the
    post-increment "new" component totals."""

    return (
        entry["basic"] + entry["da"] + entry["hra"] + entry["conveyance"]
        + entry["lta"] + entry["daily"] + entry["other"]
    )


def _load_increment_rows(increment_file_content):
    wb = openpyxl.load_workbook(io.BytesIO(increment_file_content), data_only=False)
    ws = wb.active
    headers = header_map(ws)

    columns = {name: get_col(headers, name) for name in REQUIRED_INCREMENT_COLUMNS}
    missing_columns = [name for name, col in columns.items() if col is None]
    if missing_columns:
        raise ValueError(
            "Increment file is missing required column(s): "
            + ", ".join(missing_columns)
        )

    rows = []
    for row in range(2, ws.max_row + 1):
        code = clean_code(ws.cell(row, columns["Code"]).value)
        if not code:
            continue

        rows.append({
            "code": code,
            "employee_name": ws.cell(row, columns["Employee Name"]).value,
            "basic": number(ws.cell(row, columns["Fixed Basic 51%"]).value),
            "da": number(ws.cell(row, columns["Dearness Allowance"]).value),
            "hra": number(ws.cell(row, columns["Fixed HRA"]).value),
            "conveyance": number(ws.cell(row, columns["Conveyance"]).value),
            "lta": number(ws.cell(row, columns["LTA"]).value),
            "daily": number(ws.cell(row, columns["Daily Allowance"]).value),
            "other": number(ws.cell(row, columns["Other Allowance"]).value),
        })

    if not rows:
        raise ValueError("No Increment records were found.")

    return rows


# Master DataFrame column names (case/whitespace-insensitive lookup via
# _find_dataframe_column). Kept as the same literal names Modules/increment.py
# already uses, since that is the established convention across the app.
#
# (key, header_name, occurrence, required) -- the real Master layout has
# "Fixed Gross" TWICE (once as the Fixed-salary component total, once
# again later in the sheet) and "LTA" appears both here (Fixed section)
# and again, with a trailing space, in a separate Inclusion-breakdown
# section further along -- so a plain name lookup would be ambiguous.
# occurrence mirrors get_col()'s existing occurrence parameter (used the
# same way for Monthly below) rather than inventing a different scheme.
MASTER_COLUMN_SPECS = [
    ("basic", "Fixed Basic 51%", 0, True),
    ("hra", "Fixed HRA", 0, True),
    ("conveyance", "Conveyance", 0, True),
    ("sodexo", "Fixed Sodexo", 0, True),
    ("fixed_other", "Fixed Other Allowance", 0, True),
    ("special", "Fixed Special Allowance", 0, True),
    ("da", "Dearness Allowance", 0, True),
    ("lta", "LTA", 0, True),
    ("daily", "Daily Allowance", 0, True),
    ("fixed_gross", "Fixed Gross", 0, True),
    ("fixed_gross_2", "Fixed Gross", 1, False),
    # Optional: used to flow the increment into Gross Amount / Net Salary
    # (see process_increment_master()). Not required, since older Master
    # files may not have these columns -- if absent, they're left alone.
    ("inclusion_total", "Inclusion Total", 0, False),
    ("exclusion_total", "Exclusion Total", 0, False),
]

INCREMENT_AMOUNT_COLUMN = "Increment Amount"


def _find_dataframe_column(columns, target_name, occurrence=0):
    """Case-insensitive, whitespace-insensitive column lookup, with
    occurrence support for duplicate header names (mirrors get_col())."""

    normalized_target = " ".join(str(target_name).strip().lower().split())
    matches = [
        col for col in columns
        if " ".join(str(col).strip().lower().split()) == normalized_target
    ]

    if len(matches) <= occurrence:
        return None

    return matches[occurrence]


def process_increment_master(increment_file_content, master_df, code_column):
    """
    Apply the increment to the Master DataFrame and build the
    increment_map that will later be applied to the Monthly Wage Sheet by
    apply_increment_to_monthly().

    The live app's canonical Master is a parquet-backed pandas DataFrame
    with no live formulas (see module docstring), so unlike the Monthly
    phase this updates the DataFrame directly: Basic, HRA, Conveyance,
    DA, LTA, Daily Allowance and Other Allowance are incremented, and
    Fixed Gross is recomputed as Basic+HRA+Conveyance+Sodexo+OtherFixed+
    Special. Inclusion Total / Exclusion Total (if present) are increased
    by the same deltas, so Gross Amount / Net Salary reflect the
    increment. "Increment Amount" is the sum of the increment VALUES from
    the Increment file itself (the size of the raise), not the employee's
    new salary total.

    `code_column` is the actual employee-code column name in master_df,
    already resolved by the caller (e.g. via the app's existing
    select_best_id_column()/POSSIBLE_ID_COLS) — this module does not
    re-implement ID-column detection.

    Returns a dict with: updated_master_df, increment_map, report_rows,
    missing_rows, employees_processed, employees_matched,
    missing_employee_records.
    """

    print("Increment processing started (Master phase)", file=sys.stderr)

    if not increment_file_content:
        raise ValueError("Increment file content is empty.")
    if master_df is None or master_df.empty:
        raise ValueError("Master file is empty.")
    if not code_column or code_column not in master_df.columns:
        raise ValueError("Employee code column not found in Master file.")

    print("Increment workbook opened", file=sys.stderr)
    increment_rows = _load_increment_rows(increment_file_content)
    print(f"Increment records loaded: {len(increment_rows)}", file=sys.stderr)

    master_columns = {}
    for key, name, occurrence, required in MASTER_COLUMN_SPECS:
        master_columns[key] = _find_dataframe_column(master_df.columns, name, occurrence)

    missing_master_columns = [
        name for key, name, occurrence, required in MASTER_COLUMN_SPECS
        if required and master_columns[key] is None
    ]
    if missing_master_columns:
        raise ValueError(
            "Master file is missing required column(s) for Increment "
            "processing: " + ", ".join(missing_master_columns)
        )
    print(f"Master columns resolved: { {k: v for k, v in master_columns.items() if v} }", file=sys.stderr)

    updated_master_df = master_df.copy()

    numeric_columns = [col for col in master_columns.values() if col is not None]
    for col in numeric_columns:
        updated_master_df[col] = pd.to_numeric(
            updated_master_df[col], errors="coerce"
        ).fillna(0.0)

    increment_amount_col = _find_dataframe_column(updated_master_df.columns, INCREMENT_AMOUNT_COLUMN)
    if increment_amount_col is None:
        increment_amount_col = INCREMENT_AMOUNT_COLUMN
        updated_master_df[increment_amount_col] = 0.0
        print(f"'{INCREMENT_AMOUNT_COLUMN}' column not found in Master -- created it", file=sys.stderr)
    else:
        updated_master_df[increment_amount_col] = pd.to_numeric(
            updated_master_df[increment_amount_col], errors="coerce"
        ).fillna(0.0)
        print(f"'{INCREMENT_AMOUNT_COLUMN}' column found in Master -- updating it", file=sys.stderr)

    code_series = (
        updated_master_df[code_column].astype(str).str.strip().str.upper()
    )

    increment_map = {}
    report_rows = []
    missing_rows = []

    for entry in increment_rows:
        code = entry["code"]
        employee_name = entry["employee_name"]

        matches = updated_master_df.index[code_series == code]

        master_updated = False
        new_values = None
        if len(matches) > 0:
            master_updated = True
            idx = matches[0]

            old_basic = float(updated_master_df.at[idx, master_columns["basic"]])
            old_hra = float(updated_master_df.at[idx, master_columns["hra"]])

            updated_master_df.at[idx, master_columns["basic"]] += entry["basic"]
            updated_master_df.at[idx, master_columns["hra"]] += entry["hra"]
            updated_master_df.at[idx, master_columns["conveyance"]] += entry["conveyance"]
            updated_master_df.at[idx, master_columns["fixed_other"]] += entry["other"]
            updated_master_df.at[idx, master_columns["da"]] += entry["da"]
            updated_master_df.at[idx, master_columns["lta"]] += entry["lta"]
            updated_master_df.at[idx, master_columns["daily"]] += entry["daily"]

            # New (post-increment) component totals -- used for the
            # Fixed Gross recompute and the report's "New X" columns
            # below. "Increment Amount" itself is NOT built from these --
            # it's the sum of the raw deltas in `entry` (see below).
            new_values = {
                "basic": float(updated_master_df.at[idx, master_columns["basic"]]),
                "hra": float(updated_master_df.at[idx, master_columns["hra"]]),
                "da": float(updated_master_df.at[idx, master_columns["da"]]),
                "conveyance": float(updated_master_df.at[idx, master_columns["conveyance"]]),
                "lta": float(updated_master_df.at[idx, master_columns["lta"]]),
                "daily": float(updated_master_df.at[idx, master_columns["daily"]]),
                "other": float(updated_master_df.at[idx, master_columns["fixed_other"]]),
            }

            new_fixed_gross = round(
                new_values["basic"] + new_values["hra"] + new_values["conveyance"]
                + updated_master_df.at[idx, master_columns["sodexo"]]
                + new_values["other"]
                + updated_master_df.at[idx, master_columns["special"]],
                0,
            )
            updated_master_df.at[idx, master_columns["fixed_gross"]] = new_fixed_gross
            if master_columns.get("fixed_gross_2") and master_columns["fixed_gross_2"] != master_columns["fixed_gross"]:
                updated_master_df.at[idx, master_columns["fixed_gross_2"]] = new_fixed_gross

            # Flow the increment into Gross Amount / Net Salary: add the
            # same deltas already applied above onto Inclusion Total
            # (Basic+DA+Other+LTA+Daily) and Exclusion Total
            # (HRA+Conveyance), matching the real Master template's own
            # section layout. Optional columns -- left alone if absent.
            if master_columns.get("inclusion_total"):
                inclusion_delta = entry["basic"] + entry["da"] + entry["other"] + entry["lta"] + entry["daily"]
                updated_master_df.at[idx, master_columns["inclusion_total"]] += inclusion_delta
            if master_columns.get("exclusion_total"):
                exclusion_delta = entry["hra"] + entry["conveyance"]
                updated_master_df.at[idx, master_columns["exclusion_total"]] += exclusion_delta

            # Increment Amount = sum of the increment VALUES from the
            # Increment file (the size of the raise), not the new salary
            # total -- this must NOT include any existing/original
            # component value.
            total = increment_total(entry)
            updated_master_df.at[idx, increment_amount_col] = total

            increment_map[code] = {
                "employee_name": employee_name,
                "basic": entry["basic"],
                "da": entry["da"],
                "hra": entry["hra"],
                "conveyance": entry["conveyance"],
                "lta": entry["lta"],
                "daily": entry["daily"],
                "other": entry["other"],
                "total": total,
            }
            print(
                f"Employee matched: {code} | Increment calculated: {total} | "
                f"Master Basic {old_basic} -> {new_values['basic']} | "
                f"Master HRA {old_hra} -> {new_values['hra']}",
                file=sys.stderr,
            )
        else:
            missing_rows.append([code, employee_name, "Master"])
            print(f"Employee NOT found in Master: {code} ({employee_name})", file=sys.stderr)

        report_rows.append([
            code,
            employee_name,
            old_basic if master_updated else "",
            entry["basic"],
            new_values["basic"] if master_updated else "",
            old_hra if master_updated else "",
            entry["hra"],
            new_values["hra"] if master_updated else "",
            entry["da"],
            entry["conveyance"],
            entry["lta"],
            entry["daily"],
            entry["other"],
            total if master_updated else "",
            "YES" if master_updated else "NO",
            "PENDING",
            new_values["da"] if master_updated else "",
            new_values["conveyance"] if master_updated else "",
            new_values["lta"] if master_updated else "",
            new_values["daily"] if master_updated else "",
            new_values["other"] if master_updated else "",
        ])

    if not increment_map:
        raise ValueError(
            "Increment file was processed, but no employee Code matched "
            "the Master file."
        )

    print(f"Master Increment Amount updated for {len(increment_map)} employee(s)", file=sys.stderr)

    return {
        "updated_master_df": updated_master_df,
        "increment_map": increment_map,
        "report_rows": report_rows,
        "missing_rows": missing_rows,
        "employees_processed": len(report_rows),
        "employees_matched": len(increment_map),
        "missing_employee_records": len(missing_rows),
        "increment_amount_column": increment_amount_col,
    }


def apply_increment_to_monthly(monthly_file_content, increment_map):
    """
    Apply a previously computed increment_map (from process_increment_master)
    to a Monthly Wage Sheet workbook.

    Returns (updated_monthly_bytes, updated_count, missing_codes).
    """

    print("Increment processing started (Monthly phase)", file=sys.stderr)

    if not monthly_file_content:
        raise ValueError("Monthly/Wage Sheet file content is empty.")
    if not increment_map:
        raise ValueError("No pending increment data to apply.")

    monthly_wb = openpyxl.load_workbook(io.BytesIO(monthly_file_content), data_only=False)
    monthly_values_wb = openpyxl.load_workbook(io.BytesIO(monthly_file_content), data_only=True)
    monthly_ws = monthly_wb.active
    monthly_values_ws = monthly_values_wb.active
    print(f"Monthly/Wage Sheet workbook opened, sheet={monthly_ws.title!r}", file=sys.stderr)

    monthly_headers = header_map(monthly_ws)
    columns = {
        key: get_col(monthly_headers, name, 0)
        for key, name in MONTHLY_COLUMN_NAMES.items()
    }
    fixed_gross_2 = get_col(monthly_headers, "Fixed Gross", 1)

    missing_columns = [
        MONTHLY_COLUMN_NAMES[key] for key, col in columns.items() if col is None
    ]
    if missing_columns:
        raise ValueError(
            "Monthly/Wage Sheet is missing required column(s) for "
            "Increment processing: " + ", ".join(missing_columns)
        )
    print(f"Required headers found: {list(MONTHLY_COLUMN_NAMES.values())}", file=sys.stderr)

    increment_amount_col = get_col(monthly_headers, INCREMENT_AMOUNT_COLUMN)
    if increment_amount_col is None:
        increment_amount_col = monthly_ws.max_column + 1
        monthly_values_ws.cell(row=1, column=increment_amount_col).value = INCREMENT_AMOUNT_COLUMN
        print(f"'{INCREMENT_AMOUNT_COLUMN}' column not found in Monthly -- created at column {increment_amount_col}", file=sys.stderr)
    else:
        print(f"'{INCREMENT_AMOUNT_COLUMN}' column found in Monthly at column {increment_amount_col} -- updating it", file=sys.stderr)

    monthly_map = build_code_map(monthly_ws)
    print(f"Employee records loaded from Monthly/Wage Sheet: {len(monthly_map)}", file=sys.stderr)

    updated_count = 0
    missing_codes = []

    for code, entry in increment_map.items():
        if code not in monthly_map:
            missing_codes.append(code)
            print(f"Employee NOT found in Monthly/Wage Sheet: {code}", file=sys.stderr)
            continue

        row = monthly_map[code]

        original_basic = number(monthly_values_ws.cell(row, columns["basic"]).value)
        original_da = number(monthly_values_ws.cell(row, columns["da"]).value)
        original_other = number(monthly_values_ws.cell(row, columns["other"]).value)
        original_lta = number(monthly_values_ws.cell(row, columns["lta"]).value)
        original_daily = number(monthly_values_ws.cell(row, columns["daily"]).value)
        original_hra = number(monthly_values_ws.cell(row, columns["hra"]).value)
        original_conveyance = number(monthly_values_ws.cell(row, columns["conveyance"]).value)
        original_fixed_other = number(monthly_values_ws.cell(row, columns["fixed_other"]).value)
        original_sodexo = number(monthly_values_ws.cell(row, columns["sodexo"]).value)
        original_special = number(monthly_values_ws.cell(row, columns["special"]).value)

        new_basic = original_basic + entry["basic"]
        new_da = original_da + entry["da"]
        new_other = original_other + entry["other"]
        new_lta = original_lta + entry["lta"]
        new_daily = original_daily + entry["daily"]
        new_hra = original_hra + entry["hra"]
        new_conveyance = original_conveyance + entry["conveyance"]
        new_fixed_other = original_fixed_other + entry["other"]

        monthly_values_ws.cell(row, columns["basic"]).value = new_basic
        monthly_values_ws.cell(row, columns["da"]).value = new_da
        monthly_values_ws.cell(row, columns["other"]).value = new_other
        monthly_values_ws.cell(row, columns["lta"]).value = new_lta
        monthly_values_ws.cell(row, columns["daily"]).value = new_daily
        monthly_values_ws.cell(row, columns["hra"]).value = new_hra
        monthly_values_ws.cell(row, columns["conveyance"]).value = new_conveyance
        monthly_values_ws.cell(row, columns["fixed_other"]).value = new_fixed_other

        new_fixed_gross = round(
            new_basic + new_hra + new_conveyance + original_sodexo + new_fixed_other + original_special,
            0,
        )
        monthly_values_ws.cell(row, columns["fixed_gross"]).value = new_fixed_gross
        if fixed_gross_2 and fixed_gross_2 != columns["fixed_gross"]:
            monthly_values_ws.cell(row, fixed_gross_2).value = new_fixed_gross

        # Increment Amount = sum of the increment VALUES from the
        # Increment file (the size of the raise), not the new salary
        # total -- matching process_increment_master(). `entry` already
        # holds those deltas (basic/da/hra/conveyance/lta/daily/other),
        # and `entry["total"]` was computed the same way in Phase 1.
        total = entry.get("total")
        if total is None:
            total = increment_total(entry)
        monthly_values_ws.cell(row, increment_amount_col).value = total

        # Flow the increment into Gross Amount / Net Salary: add the same
        # deltas already applied above onto Inclusion Total
        # (Basic+DA+Other+LTA+Daily) and Exclusion Total
        # (HRA+Conveyance), matching the real Wage Sheet template's own
        # section layout and process_increment_master()'s Master-side
        # update above.
        original_inclusion_total = number(monthly_values_ws.cell(row, columns["inclusion"]).value)
        inclusion_delta = entry["basic"] + entry["da"] + entry["other"] + entry["lta"] + entry["daily"]
        monthly_values_ws.cell(row, columns["inclusion"]).value = original_inclusion_total + inclusion_delta

        original_exclusion_total = number(monthly_values_ws.cell(row, columns["exclusion"]).value)
        exclusion_delta = entry["hra"] + entry["conveyance"]
        monthly_values_ws.cell(row, columns["exclusion"]).value = original_exclusion_total + exclusion_delta

        print(
            f"Employee matched: {code} | Increment calculated: {total} | "
            f"Monthly Basic {original_basic} -> {new_basic} | "
            f"Monthly Increment Amount updated",
            file=sys.stderr,
        )

        updated_count += 1

    if updated_count == 0:
        raise ValueError(
            "Increment data was pending, but no employee Code matched the "
            "Monthly/Wage Sheet.\n\n"
            f"Pending Increment Codes: {list(increment_map.keys())}"
        )

    # NOTE: We save monthly_values_wb (loaded with data_only=True), not
    # monthly_wb (data_only=False). Saving a workbook that was loaded with
    # data_only=False discards the cached results of every UNTOUCHED
    # formula cell in the sheet (e.g. Basic Pay, HRA, Inclusion/Exclusion
    # Total are '=ROUND(...)'/'=SUM(...)' formulas for employees this
    # function doesn't touch) -- openpyxl never read those cached values
    # into memory in that mode, so on save they come back blank, and every
    # non-incremented employee's Basic/HRA/Exclusion silently reads as 0
    # downstream. monthly_values_wb has each formula cell already resolved
    # to its last-calculated number, so saving it freezes every untouched
    # cell at its correct current value while still allowing the specific
    # cells above to be overwritten with the new incremented numbers.
    force_recalculation(monthly_values_wb)

    output_io = io.BytesIO()
    monthly_values_wb.save(output_io)
    output_io.seek(0)
    monthly_bytes = output_io.getvalue()
    print(f"Monthly/Wage Sheet file saved ({updated_count} employee(s) updated)", file=sys.stderr)

    return monthly_bytes, updated_count, missing_codes


def apply_increment_map_to_dataframe(monthly_df, increment_map, code_column=None):
    """DataFrame-level twin of apply_increment_to_monthly() above, for a
    Monthly representation that has already been flattened to plain
    values (no live Excel formulas left to preserve) -- e.g. Modules/
    module_4_monthlques.py's already-uploaded-Monthly-Excel snapshot
    (module docstring: "Post-upload Page 4 component sync"), reopened
    AFTER a Page 4 Increment Process click that comes after Page 7's
    Monthly Excel was already uploaded.

    Applies the EXACT same math as apply_increment_to_monthly() (this is a
    faithful port of that function's per-employee arithmetic onto
    DataFrame columns instead of openpyxl cells -- see the comments there
    for why each step exists -- not a second, independently-arrived-at
    calculation), against MONTHLY_COLUMN_NAMES since a flattened Monthly
    DataFrame carries those same statutory column names.

    Returns (updated_df, updated_count, missing_codes). Never mutates
    monthly_df in place.
    """
    if monthly_df is None or monthly_df.empty:
        return monthly_df, 0, list(increment_map.keys())

    code_column = code_column or _find_dataframe_column(monthly_df.columns, "Code")
    if code_column is None:
        return monthly_df, 0, list(increment_map.keys())

    columns = {
        key: _find_dataframe_column(monthly_df.columns, name)
        for key, name in MONTHLY_COLUMN_NAMES.items()
    }
    missing_columns = [MONTHLY_COLUMN_NAMES[key] for key, col in columns.items() if col is None]
    if missing_columns:
        return monthly_df, 0, list(increment_map.keys())

    updated_df = monthly_df.copy()
    for col in columns.values():
        updated_df[col] = pd.to_numeric(updated_df[col], errors="coerce").fillna(0.0)

    increment_amount_col = _find_dataframe_column(updated_df.columns, INCREMENT_AMOUNT_COLUMN)
    if increment_amount_col is None:
        increment_amount_col = INCREMENT_AMOUNT_COLUMN
        updated_df[increment_amount_col] = 0.0
    else:
        updated_df[increment_amount_col] = pd.to_numeric(updated_df[increment_amount_col], errors="coerce").fillna(0.0)

    code_series = updated_df[code_column].astype(str).str.strip().str.upper()

    updated_count = 0
    missing_codes = []
    for code, entry in increment_map.items():
        matches = updated_df.index[code_series == code]
        if len(matches) == 0:
            missing_codes.append(code)
            continue
        idx = matches[0]

        new_basic = updated_df.at[idx, columns["basic"]] + entry["basic"]
        new_da = updated_df.at[idx, columns["da"]] + entry["da"]
        new_other = updated_df.at[idx, columns["other"]] + entry["other"]
        new_lta = updated_df.at[idx, columns["lta"]] + entry["lta"]
        new_daily = updated_df.at[idx, columns["daily"]] + entry["daily"]
        new_hra = updated_df.at[idx, columns["hra"]] + entry["hra"]
        new_conveyance = updated_df.at[idx, columns["conveyance"]] + entry["conveyance"]
        new_fixed_other = updated_df.at[idx, columns["fixed_other"]] + entry["other"]

        updated_df.at[idx, columns["basic"]] = new_basic
        updated_df.at[idx, columns["da"]] = new_da
        updated_df.at[idx, columns["other"]] = new_other
        updated_df.at[idx, columns["lta"]] = new_lta
        updated_df.at[idx, columns["daily"]] = new_daily
        updated_df.at[idx, columns["hra"]] = new_hra
        updated_df.at[idx, columns["conveyance"]] = new_conveyance
        updated_df.at[idx, columns["fixed_other"]] = new_fixed_other

        updated_df.at[idx, columns["fixed_gross"]] = round(
            new_basic + new_hra + new_conveyance
            + updated_df.at[idx, columns["sodexo"]] + new_fixed_other
            + updated_df.at[idx, columns["special"]],
            0,
        )

        total = entry.get("total")
        if total is None:
            total = increment_total(entry)
        updated_df.at[idx, increment_amount_col] = total

        inclusion_delta = entry["basic"] + entry["da"] + entry["other"] + entry["lta"] + entry["daily"]
        updated_df.at[idx, columns["inclusion"]] = updated_df.at[idx, columns["inclusion"]] + inclusion_delta

        exclusion_delta = entry["hra"] + entry["conveyance"]
        updated_df.at[idx, columns["exclusion"]] = updated_df.at[idx, columns["exclusion"]] + exclusion_delta

        updated_count += 1

    return updated_df, updated_count, missing_codes


def build_increment_report(report_rows, missing_rows, output_folder):
    """
    Build the Increment Update Report workbook (Increment Report +
    Missing Employees sheets), matching Modules/increment.py's report
    format.
    """

    os.makedirs(output_folder, exist_ok=True)

    report_wb = openpyxl.Workbook()
    report_ws = report_wb.active
    report_ws.title = "Increment Report"

    report_ws.append(REPORT_HEADERS)
    for row in report_rows:
        report_ws.append(row)

    missing_ws = report_wb.create_sheet("Missing Employees")
    missing_ws.append(["Code", "Employee Name", "Missing From"])
    for row in missing_rows:
        missing_ws.append(row)

    for ws in report_wb.worksheets:
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)

        for column in ws.columns:
            maximum = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                if cell.value is not None:
                    maximum = max(maximum, len(str(cell.value)))
            ws.column_dimensions[column_letter].width = min(maximum + 2, 40)

    timestamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    update_report_path = os.path.join(
        output_folder, f"Increment_Update_Report_{timestamp}.xlsx"
    )
    report_wb.save(update_report_path)

    return update_report_path
