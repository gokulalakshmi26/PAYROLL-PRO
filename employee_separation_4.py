"""
employee_separation_4.py — Employee Separation processing for Page 4.

Isolated, additive step, matching the exact two-phase pattern already used
by increment_4.py / promotion_4.py / Modules/new_hire_processing.py:

  Phase 1 (process_employee_separation_master): applied immediately when
  Page 4's Continue is clicked. Removes the separated employees from the
  Master DataFrame right away and returns a small "pending" map of who was
  separated, so Phase 2 can act on them once Monthly Payroll data actually
  exists.

  Phase 2 (apply_separation_to_monthly): applied later, from
  upload_monthly_file() in Modules/module_4_monthlques.py, once the Monthly
  Excel is uploaded. Computes each separated employee's Full & Final
  settlement from the *original* Monthly Payroll figures (proration,
  worked days, Employer PF), removes their row from the Monthly dataframe,
  and returns the settlement records.

This module owns NO Flask routes -- module_4_monthlques.py is responsible
for both endpoints and for calling into this module, exactly like it
already does for increment_4.py / promotion_4.py.

Settlement math itself is NOT reimplemented here. It is reused directly
from separation_engine.py (prorate(), compute_settlement_row(),
recalc_employer_pf(), COMPONENT_ALIASES, SETTLEMENT_COLUMN_ORDER,
write_excel/style_workbook) -- the exact same engine already used by the
standalone /api/run-separation workflow (Modules/module_11_separation.py) --
so there is only ever one settlement formula in the codebase, not two.

Employee-code matching uses the *application's* own normalize_id /
find_matching_column (imported from Modules/module_4_monthlques.py) rather
than separation_engine.py's own copies, so identification behaves exactly
like every other Page 4 module (Increment/Promotion/New Hire) and the
Master/Monthly files it already matches against.
"""

import os
import sys
from datetime import datetime, timezone

import pandas as pd

sys.path.append(os.path.abspath(os.path.dirname(__file__)))

try:
    from Modules.module_4_monthlques import normalize_id, find_matching_column, POSSIBLE_ID_COLS
except ImportError:
    # Fallback for local/standalone testing if module structure is not fully available.
    print("Warning: Running in fallback mode for employee_separation_4. Imports may fail.", file=sys.stderr)
    def normalize_id(x):
        return str(x).strip() if x is not None else ""
    def find_matching_column(cols, candidates):
        return candidates[0] if candidates and candidates[0] in cols else None
    POSSIBLE_ID_COLS = ['code', 'employee id']

from separation_engine import (
    POSSIBLE_NAME_COLS,
    POSSIBLE_EXIT_DATE_COLS,
    POSSIBLE_REASON_COLS,
    POSSIBLE_LOP_COLS,
    COMPONENT_ALIASES,
    SETTLEMENT_COLUMN_ORDER,
    MONEY_COLUMNS,
    DEFAULT_PF_RATE,
    find_col,
    safe_get_str,
    compute_settlement_row,
    write_excel,
)

# Statutory PF wage ceiling used by the Page 4 Employee Separation workflow
# specifically (Employer PF = min(Basic Pay, 15000) x 12%). This does not
# change separation_engine.py's own default (uncapped) behaviour used by
# /api/run-separation -- it is passed explicitly as an argument here.
SEPARATION_PF_CAP = 15000


def process_employee_separation_master(separation_df, master_df, id_col_master):
    """
    Page 4 Continue, Phase 1: identify every valid employee in the uploaded
    Employee Separation file, remove them from the Master DataFrame, and
    build a pending map of who was separated (keyed by normalized Employee
    ID) for Phase 2 -- apply_separation_to_monthly() below -- to settle once
    Monthly Payroll data is available.

    Validates required columns up front; raises ValueError (without
    touching master_df) if the file is missing any of them, matching
    separation_engine.py's own validation.

    Returns a dict:
        {
            "updated_master_df": DataFrame,
            "pending_map": {norm_id: {employee_id, employee_name,
                                       date_of_exit (ISO string), reason}},
            "employees_processed": int,   # valid, dated rows in the file
            "removed_count": int,         # employees actually removed from Master
            "missing_in_master": [str],   # normalized IDs not found in Master
            "invalid_date_count": int,    # rows skipped for an unparseable Date of Exit
        }
    """
    sep_id_col = find_matching_column(separation_df.columns, POSSIBLE_ID_COLS)
    sep_name_col = find_matching_column(separation_df.columns, POSSIBLE_NAME_COLS)
    sep_date_col = find_matching_column(separation_df.columns, POSSIBLE_EXIT_DATE_COLS)
    sep_reason_col = find_matching_column(separation_df.columns, POSSIBLE_REASON_COLS)

    missing_cols = [
        label for label, col in [
            ("Employee ID", sep_id_col), ("Employee Name", sep_name_col),
            ("Date of Exit", sep_date_col), ("Reason", sep_reason_col),
        ] if col is None
    ]
    if missing_cols:
        raise ValueError(
            f"Employee Separation file is missing required column(s): {', '.join(missing_cols)}"
        )

    if id_col_master not in master_df.columns:
        raise ValueError("Could not find Employee ID column in the Master file.")

    existing_ids = set(master_df[id_col_master].apply(normalize_id))

    pending_map = {}
    codes_to_remove = set()
    missing_in_master = []
    employees_processed = 0
    invalid_date_count = 0

    for _, row in separation_df.iterrows():
        norm_id = normalize_id(row.get(sep_id_col))
        if not norm_id:
            continue
        employees_processed += 1

        date_of_exit = pd.to_datetime(row.get(sep_date_col), errors="coerce", dayfirst=True)
        if pd.isna(date_of_exit):
            invalid_date_count += 1
            continue

        if norm_id not in existing_ids:
            missing_in_master.append(norm_id)
            continue

        raw_name = row.get(sep_name_col)
        raw_reason = row.get(sep_reason_col)
        codes_to_remove.add(norm_id)
        pending_map[norm_id] = {
            "employee_id": norm_id,
            "employee_name": "" if pd.isna(raw_name) else str(raw_name).strip(),
            "date_of_exit": date_of_exit.isoformat(),
            "reason": "" if pd.isna(raw_reason) else str(raw_reason).strip(),
        }

    if not codes_to_remove:
        # Nothing valid to separate -- Master is returned completely untouched.
        return {
            "updated_master_df": master_df,
            "pending_map": {},
            "employees_processed": employees_processed,
            "removed_count": 0,
            "missing_in_master": missing_in_master,
            "invalid_date_count": invalid_date_count,
        }

    master_norm_ids = master_df[id_col_master].apply(normalize_id)
    updated_master_df = master_df[~master_norm_ids.isin(codes_to_remove)].reset_index(drop=True)

    return {
        "updated_master_df": updated_master_df,
        "pending_map": pending_map,
        "employees_processed": employees_processed,
        "removed_count": len(codes_to_remove),
        "missing_in_master": missing_in_master,
        "invalid_date_count": invalid_date_count,
    }


def build_attendance_lop_map(attendance_df):
    """
    Build a {normalized_employee_id: total_lop_days} map from an Attendance
    dataframe, for use as Phase 2's worked-days input. Uses the same
    POSSIBLE_LOP_COLS alias list separation_engine.py's own standalone
    workflow uses, but keyed with the application's own normalize_id so
    lookups line up with Master/Monthly IDs. Returns {} if no usable
    ID/LOP Days columns are found (worked-days then falls back to 0 LOP,
    matching separation_engine.py's own behaviour when Attendance is
    missing).
    """
    if attendance_df is None or attendance_df.empty:
        return {}

    att_id_col = find_matching_column(attendance_df.columns, POSSIBLE_ID_COLS)
    att_lop_col = find_col(attendance_df, POSSIBLE_LOP_COLS)
    if not att_id_col or not att_lop_col:
        return {}

    lop_by_id = {}
    for _, row in attendance_df.iterrows():
        norm_id = normalize_id(row.get(att_id_col))
        if not norm_id:
            continue
        try:
            lop_value = float(row.get(att_lop_col) or 0)
        except (TypeError, ValueError):
            lop_value = 0.0
        lop_by_id[norm_id] = lop_by_id.get(norm_id, 0.0) + lop_value

    return lop_by_id


def apply_separation_to_monthly(
    monthly_df,
    pending_map,
    id_col_monthly,
    attendance_lop_by_id=None,
    pf_rate=DEFAULT_PF_RATE,
    pf_cap=SEPARATION_PF_CAP,
):
    """
    Monthly Excel upload, Phase 2: for every employee in pending_map (built
    by process_employee_separation_master() above at Page 4 Continue),
    compute their Full & Final settlement record from the *original*
    Monthly Payroll row -- before any row is removed, matching
    separation_engine.py's own rule that settlement must be computed before
    the active files are trimmed -- using separation_engine.py's existing
    compute_settlement_row() (prorate() + recalc_employer_pf() under the
    hood). No settlement formula is duplicated here. Removes each settled
    employee's row from monthly_df afterward.

    Returns (updated_monthly_df, settlement_df, processed_count, missing_ids)
    where missing_ids lists pending employees who could not be found in
    Monthly Payroll -- their row is left untouched (nothing to remove) and
    no settlement record is produced for them.
    """
    empty_settlement = pd.DataFrame(columns=SETTLEMENT_COLUMN_ORDER)

    if not pending_map:
        return monthly_df, empty_settlement, 0, []

    if id_col_monthly not in monthly_df.columns:
        return monthly_df, empty_settlement, 0, sorted(pending_map.keys())

    attendance_lop_by_id = attendance_lop_by_id or {}
    monthly_cols = {comp: find_col(monthly_df, aliases) for comp, aliases in COMPONENT_ALIASES.items()}
    monthly_name_col = find_col(monthly_df, POSSIBLE_NAME_COLS)
    monthly_norm_ids = monthly_df[id_col_monthly].apply(normalize_id)

    records = []
    missing_ids = []
    codes_to_remove = set()

    for norm_id, entry in pending_map.items():
        match_idx = monthly_df.index[monthly_norm_ids == norm_id]
        if len(match_idx) == 0:
            missing_ids.append(norm_id)
            continue

        monthly_row = monthly_df.loc[match_idx[0]]
        date_of_exit = pd.to_datetime(entry["date_of_exit"])
        employee_name = entry.get("employee_name") or (
            safe_get_str(monthly_row, monthly_name_col) if monthly_name_col else ""
        )

        record = compute_settlement_row(
            employee_id=norm_id,
            employee_name=employee_name,
            date_of_exit=date_of_exit,
            reason=entry.get("reason", ""),
            monthly_row=monthly_row,
            monthly_cols=monthly_cols,
            lop_days=attendance_lop_by_id.get(norm_id, 0.0),
            pf_rate=pf_rate,
            pf_cap=pf_cap,
        )

        # Carry payslip-critical fields from Monthly Payroll into the
        # settlement record, same field set separation_engine.py's own
        # standalone workflow already carries.
        for field_label, aliases in [
            ("PAN", ["pan"]),
            ("Bank Account Number", ["bank account number", "bank account no", "account number"]),
            ("Bank Name", ["bank name", "bank"]),
            ("UAN", ["uan", "uan number", "uan no"]),
            ("EPF Number", ["epf number", "epf no", "pf number", "member id"]),
        ]:
            col = find_col(monthly_df, aliases)
            record[field_label] = safe_get_str(monthly_row, col) if col else ""

        records.append(record)
        codes_to_remove.add(norm_id)

    settlement_df = pd.DataFrame(records, columns=SETTLEMENT_COLUMN_ORDER) if records else empty_settlement

    if codes_to_remove:
        updated_monthly_df = monthly_df[~monthly_norm_ids.isin(codes_to_remove)].reset_index(drop=True)
    else:
        updated_monthly_df = monthly_df

    return updated_monthly_df, settlement_df, len(records), missing_ids


def save_settlement_report(settlement_df, output_folder):
    """
    Write the Employee Separation settlement report as a styled Excel file
    into output_folder, named Employee_Separation_Settlement_YYYYMMDDHHMMSS.xlsx.
    Reuses separation_engine.py's own write_excel()/style_workbook() so the
    report looks identical to the one /api/run-separation already produces.
    Returns the absolute path written. Does nothing (returns None) if there
    are no settlement records.
    """
    if settlement_df is None or settlement_df.empty:
        return None

    os.makedirs(output_folder, exist_ok=True)
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%d%H%M%S")
    settlement_path = os.path.join(output_folder, f"Employee_Separation_Settlement_{timestamp}.xlsx")

    write_excel(
        settlement_df,
        settlement_path,
        sheet_name="Settlement",
        money_cols=MONEY_COLUMNS,
        bold_cols={"Inclusion Total", "Exclusion Total", "Gross", "Net Salary"},
    )

    return settlement_path
