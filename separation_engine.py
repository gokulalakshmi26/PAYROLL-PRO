from __future__ import annotations

import calendar
import os
import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import Optional

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ------------------------------------------------------------------------------
# Column-name recognition (kept structurally compatible with
# Modules/module_3_master.py::POSSIBLE_ID_COLS so the same Master/Attendance/
# Monthly Payroll files that already work with PayrollPro's Run-Payroll module
# also work here).
# ------------------------------------------------------------------------------

POSSIBLE_ID_COLS = [
    'code', 'employee code', 'emp code', 'employee id', 'emp id', 'id',
    'empid', 'employee_id', 'item code', 'item_code', 'itemid',
    'staff id', 'staff_id', 'employee no', 'employee_no', 'emp no', 'emp_no',
    'token no', 'token_no', 'member id', 'member_id', 'staff no', 'token',
    'emp. code', 'emp.id', 'sr.no.',
]

POSSIBLE_NAME_COLS = [
    'employee name', 'name', 'emp name', 'employee_name', 'staff name',
]

POSSIBLE_EXIT_DATE_COLS = [
    'date of exit', 'exit date', 'date_of_exit', 'exitdate', 'last working day',
    'lwd', 'separation date', 'relieving date',
]

POSSIBLE_REASON_COLS = [
    'reason', 'reason for exit', 'reason_for_exit', 'separation reason',
]

POSSIBLE_LOP_COLS = [
    'lop_days', 'lop days', 'lop', 'loss of pay', 'loss_of_pay',
    'loss of pay days',
]

# Component -> list of acceptable source-column aliases (lower-cased,
# whitespace-normalised). The engine matches the FIRST alias found in the
# Monthly Payroll file for each component.
COMPONENT_ALIASES = {
    "Basic Pay":                  ["basic pay", "basic salary", "fixed basic 51%"],
    "Dearness Allowance":         ["dearness allowance", "da"],
    "Other Allowance":            ["other allowance", "fixed other allowance"],
    "LTA":                        ["lta"],
    "Leave Encashment":           ["leave encashment"],
    "Daily Allowance":            ["daily allowance"],
    "Statutory Bonus":            ["statutory bonus", "bonus"],
    "Value Of House Accommodation": [
        "value of house accomodation", "value of house accommodation",
    ],
    "Conveyance Allowance":       ["conveyance allowance", "conveyance"],
    "Special Expense Allowance":  [
        "sum paid to defray special expenses", "special expense allowance",
        "special allowance", "fixed special allowance",
    ],
    "HRA": [
        "house rent allowance (hra)", "house rent allowance", "hra", "fixed hra",
    ],
    "Award / Settlement": [
        "any remuneration paid towards award/ settlement",
        "any remuneration paid towards award/settlement",
        "award/settlement", "award / settlement", "award settlement",
    ],
    "Overtime": [
        "any overtime allowance", "overtime", "overtime allowance", "ot_pay", "ot pay",
    ],
    "Commission": ["any commission", "commission"],
    "Gratuity": [
        "any gratuity payable on the termination of employment",
        "gratuity 4.81%", "gratuity",
    ],
    "Retrenchment / Ex-Gratia": [
        "any retrenchment compensation / retirement benefit payable to the "
        "employee or any ex gratia payment",
        "retrenchment / ex-gratia", "retrenchment/ex-gratia",
        "retrenchment compensation", "ex-gratia", "ex gratia", "retrenchment",
    ],
}

# Components the master prompt explicitly prorates.
PRORATE_COMPONENTS = [
    "Basic Pay", "Dearness Allowance", "Other Allowance", "LTA",
    "Leave Encashment", "Statutory Bonus", "Value Of House Accommodation",
    "Conveyance Allowance", "Special Expense Allowance", "HRA",
]

# Components carried through unchanged (never prorated).
PASS_THROUGH_COMPONENTS = [
    "Daily Allowance", "Overtime", "Commission", "Award / Settlement",
    "Gratuity", "Retrenchment / Ex-Gratia",
]

INCLUSION_COMPONENTS = [
    "Basic Pay", "Dearness Allowance", "Other Allowance", "LTA",
    "Leave Encashment", "Daily Allowance",
]

# "Employer PF Contribution" is computed by the engine itself (see
# recalc_employer_pf) and is therefore not sourced from the Monthly Payroll
# file via COMPONENT_ALIASES.
EXCLUSION_COMPONENTS = [
    "Statutory Bonus", "Value Of House Accommodation",
    "Employer PF Contribution", "Conveyance Allowance",
    "Special Expense Allowance", "HRA", "Award / Settlement", "Overtime",
    "Commission", "Gratuity", "Retrenchment / Ex-Gratia",
]

DEFAULT_PF_RATE = 0.12   # 12% employer PF, standard India statutory rate.
ROUND_DP = 2


# ------------------------------------------------------------------------------
# Small helpers (deliberately mirror module_3_master.py so behaviour is
# identical to the rest of PayrollPro)
# ------------------------------------------------------------------------------

def _norm_header(x) -> str:
    return re.sub(r"\s+", " ", str(x).strip().lower()) if pd.notna(x) else ""


def normalize_id(val) -> str:
    """'123.0', '123', '  123  ' -> '123'. Leaves alphanumeric codes (F0001) intact."""
    if pd.isna(val) or str(val).strip() in ("", "nan", "none"):
        return ""
    s = str(val).strip()
    try:
        return str(int(float(s)))
    except ValueError:
        return s[:-2] if s.endswith(".0") else s


def safe_get(row, col) -> float:
    if col is None or col not in row:
        return 0.0
    val = row[col]
    if isinstance(val, pd.Series):
        val = val.iloc[0]
    if pd.notna(val):
        try:
            return float(val)
        except (ValueError, TypeError):
            return 0.0
    return 0.0


def safe_get_str(row, col) -> str:
    if col is None or col not in row:
        return ""
    val = row[col]
    if isinstance(val, pd.Series):
        val = val.iloc[0]
    return str(val).strip() if pd.notna(val) else ""


def find_header_row(table: pd.DataFrame) -> int:
    """Scan the first 20 rows to find the one that looks like a header row."""
    for idx in range(min(20, len(table))):
        vals = [_norm_header(x) for x in table.iloc[idx].tolist() if pd.notna(x)]
        has_id = any(v in POSSIBLE_ID_COLS for v in vals)
        has_name = any(v in POSSIBLE_NAME_COLS for v in vals)
        if has_id and (has_name or len(vals) > 3):
            return idx
    return 0


def load_excel_smart(path: str, sheet_name=0) -> pd.DataFrame:
    """Load an Excel file, auto-detect the header row, return a clean, lower-
    cased-column DataFrame. Tries the requested sheet first, then falls back
    to the first sheet if it doesn't exist."""
    try:
        raw = pd.read_excel(path, header=None, sheet_name=sheet_name)
    except Exception:
        raw = pd.read_excel(path, header=None, sheet_name=0)

    header_idx = find_header_row(raw)
    raw.columns = [_norm_header(c) for c in raw.iloc[header_idx]]
    df = raw.iloc[header_idx + 1:].reset_index(drop=True)

    # Drop fully-blank rows (common in templated Excel files) and fully-blank
    # duplicate/unnamed columns.
    df = df.dropna(how="all")
    if df.columns.has_duplicates:
        df = df.loc[:, ~df.columns.duplicated()]

    return df


def find_col(df: pd.DataFrame, aliases: list[str]) -> Optional[str]:
    cols = {c: _norm_header(c) for c in df.columns}
    for alias in aliases:
        alias_n = _norm_header(alias)
        for orig, norm in cols.items():
            if norm == alias_n:
                return orig
    # loose contains-match fallback
    for alias in aliases:
        alias_n = _norm_header(alias)
        for orig, norm in cols.items():
            if alias_n in norm or norm in alias_n:
                return orig
    return None


def find_id_col(df: pd.DataFrame) -> Optional[str]:
    return find_col(df, POSSIBLE_ID_COLS)


def r2(x: float) -> float:
    return round(float(x) + 0.0, ROUND_DP)


# ------------------------------------------------------------------------------
# Result containers
# ------------------------------------------------------------------------------

@dataclass
class SeparationIssue:
    employee_id: str
    employee_name: str
    issue: str


@dataclass
class SeparationRunResult:
    settlement_path: str
    updated_master_path: str
    updated_attendance_path: str
    updated_monthly_path: str
    processed_count: int
    skipped_count: int
    issues: list[SeparationIssue] = field(default_factory=list)


# ------------------------------------------------------------------------------
# Core calculation for a single employee
# ------------------------------------------------------------------------------

def calendar_days_in_month(year: int, month: int) -> int:
    """Never hardcode days-in-month — always derive from the real calendar,
    including leap-year Februaries."""
    return calendar.monthrange(year, month)[1]


def recalc_employer_pf(prorated_basic: float, pf_rate: float, pf_cap: Optional[float] = None) -> float:
    """Recalculate Employer PF Contribution on the *updated / prorated* Basic
    Pay (rule #7). If the caller supplies a statutory wage ceiling (pf_cap),
    PF is computed on min(prorated_basic, pf_cap) — matching common Indian
    PF-ceiling practice — otherwise PF is a straight percentage of the
    prorated Basic Pay."""
    base = min(prorated_basic, pf_cap) if pf_cap else prorated_basic
    return r2(base * pf_rate)


def prorate(monthly_amount: float, total_days: int, worked_days: float) -> float:
    """Official business-rule formula (master prompt section 4):
        Prorated = Monthly - (Monthly / TotalDays * (TotalDays - WorkedDays))
    """
    if total_days <= 0:
        return 0.0
    prorated = monthly_amount - (monthly_amount / total_days * (total_days - worked_days))
    return r2(prorated)


def compute_settlement_row(
    employee_id: str,
    employee_name: str,
    date_of_exit: pd.Timestamp,
    reason: str,
    monthly_row: Optional[pd.Series],
    monthly_cols: dict,
    lop_days: float,
    pf_rate: float,
    pf_cap: Optional[float],
) -> dict:
    """Build one fully-calculated settlement record for a single separated
    employee. `monthly_row` may be None if the employee could not be found in
    Monthly Payroll — in that case all monetary fields are 0 and the caller
    is expected to log an issue."""

    total_days = calendar_days_in_month(date_of_exit.year, date_of_exit.month)
    exit_day = date_of_exit.day

    # Worked Days = MAX(0, (ExitDay - 1) - LOP)
    worked_days = max(0.0, (exit_day - 1) - float(lop_days or 0))
    worked_days = min(worked_days, total_days)  # sanity clamp, never exceeds the month

    monthly_values = {}
    for comp in COMPONENT_ALIASES:
        col = monthly_cols.get(comp)
        monthly_values[comp] = safe_get(monthly_row, col) if monthly_row is not None else 0.0

    settled = {}

    # Prorated components
    for comp in PRORATE_COMPONENTS:
        settled[comp] = prorate(monthly_values[comp], total_days, worked_days)

    # Pass-through (never prorated) components
    for comp in PASS_THROUGH_COMPONENTS:
        settled[comp] = r2(monthly_values[comp])

    # Employer PF — recalculated on the *prorated* Basic Pay
    settled["Employer PF Contribution"] = recalc_employer_pf(
        settled["Basic Pay"], pf_rate, pf_cap
    )

    inclusion_total = r2(sum(settled[c] for c in INCLUSION_COMPONENTS))
    exclusion_total = r2(sum(settled[c] for c in EXCLUSION_COMPONENTS))
    gross = r2(inclusion_total + exclusion_total)
    net_salary = gross

    record = {
        "Employee ID": employee_id,
        "Employee Name": employee_name,
        "Date of Exit": date_of_exit.date(),
        "Reason": reason,
        "Total Days": total_days,
        "Worked Days": worked_days,
        "Basic Pay": settled["Basic Pay"],
        "Dearness Allowance": settled["Dearness Allowance"],
        "Other Allowance": settled["Other Allowance"],
        "LTA": settled["LTA"],
        "Leave Encashment": settled["Leave Encashment"],
        "Daily Allowance": settled["Daily Allowance"],
        "Inclusion Total": inclusion_total,
        "Statutory Bonus": settled["Statutory Bonus"],
        "Value Of House Accommodation": settled["Value Of House Accommodation"],
        "Employer PF Contribution": settled["Employer PF Contribution"],
        "Conveyance Allowance": settled["Conveyance Allowance"],
        "Special Expense Allowance": settled["Special Expense Allowance"],
        "House Rent Allowance (HRA)": settled["HRA"],
        "Award / Settlement": settled["Award / Settlement"],
        "Overtime": settled["Overtime"],
        "Commission": settled["Commission"],
        "Gratuity": settled["Gratuity"],
        "Retrenchment / Ex-Gratia": settled["Retrenchment / Ex-Gratia"],
        "Exclusion Total": exclusion_total,
        "Gross": gross,
        "Net Salary": net_salary,
        "LOP Days Applied": lop_days,
        # Payslip-critical fields (filled by orchestrator from monthly_row)
        "PAN": "",
        "Bank Account Number": "",
        "Bank Name": "",
        "UAN": "",
        "EPF Number": "",
    }

    # ---- Section 18 validation (raise on internal inconsistency) ----------
    assert record["Worked Days"] >= 0, "Worked Days cannot be negative"
    assert abs(inclusion_total - sum(settled[c] for c in INCLUSION_COMPONENTS)) < 1e-6
    assert abs(exclusion_total - sum(settled[c] for c in EXCLUSION_COMPONENTS)) < 1e-6
    assert abs(gross - (inclusion_total + exclusion_total)) < 1e-6
    assert abs(net_salary - gross) < 1e-6

    return record


SETTLEMENT_COLUMN_ORDER = [
    "Employee ID", "Employee Name", "Date of Exit", "Reason",
    "Total Days", "Worked Days", "LOP Days Applied",
    "Basic Pay", "Dearness Allowance", "Other Allowance", "LTA",
    "Leave Encashment", "Daily Allowance", "Inclusion Total",
    "Statutory Bonus", "Value Of House Accommodation",
    "Employer PF Contribution", "Conveyance Allowance",
    "Special Expense Allowance", "House Rent Allowance (HRA)",
    "Award / Settlement", "Overtime", "Commission", "Gratuity",
    "Retrenchment / Ex-Gratia", "Exclusion Total", "Gross", "Net Salary",
    # Payslip-critical fields preserved from Monthly Payroll (spec §12)
    "PAN", "Bank Account Number", "Bank Name", "UAN", "EPF Number",
]

MONEY_COLUMNS = set(SETTLEMENT_COLUMN_ORDER) - {
    "Employee ID", "Employee Name", "Date of Exit", "Reason",
    "Total Days", "Worked Days",
}


# ------------------------------------------------------------------------------
# Excel styling helpers (production-grade formatting)
# ------------------------------------------------------------------------------

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TOTAL_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_workbook(path: str, money_cols: Optional[set] = None, bold_cols: Optional[set] = None):
    """Apply a clean, production-ready look to every sheet in the workbook:
    bold white-on-blue header row, currency format on money columns, borders,
    auto column width, and a frozen header row."""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    for ws in wb.worksheets:
        if ws.max_row < 1:
            continue
        headers = [c.value for c in ws[1]]

        for cell in ws[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 28

        for col_idx, header in enumerate(headers, start=1):
            col_letter = get_column_letter(col_idx)
            is_money = money_cols and header in money_cols
            is_bold = bold_cols and header in bold_cols
            max_len = len(str(header)) if header else 8
            for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                for cell in row:
                    cell.border = BORDER
                    if is_money:
                        cell.number_format = "#,##0.00"
                        cell.alignment = Alignment(horizontal="right")
                    if is_bold:
                        cell.font = Font(bold=True)
                        cell.fill = TOTAL_FILL
                    if cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 45)

    wb.save(path)


def write_excel(df: pd.DataFrame, path: str, sheet_name: str = "Sheet1",
                 money_cols: Optional[set] = None, bold_cols: Optional[set] = None,
                 extra_sheets: Optional[dict] = None):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        if extra_sheets:
            for name, extra_df in extra_sheets.items():
                extra_df.to_excel(writer, sheet_name=name, index=False)
    style_workbook(path, money_cols=money_cols, bold_cols=bold_cols)


# ------------------------------------------------------------------------------
# Main orchestration
# ------------------------------------------------------------------------------

def run_employee_separation(
    master_path: str,
    attendance_path: str,
    monthly_path: str,
    separation_path: str,
    output_dir: str,
    master_sheet="Working 1",
    pf_rate: float = DEFAULT_PF_RATE,
    pf_cap: Optional[float] = None,
) -> SeparationRunResult:
    """
    Processing order (master prompt section 16):
      Read Separation -> match IDs across Master/Attendance/Monthly ->
      compute exit period -> apply LOP -> prorate -> recalc PF ->
      Inclusion/Exclusion/Gross/Net -> write settlement -> remove employees
      from the three active files -> save all four outputs.

    Business rule #17 is honoured explicitly: the settlement is computed from
    the ORIGINAL Monthly Payroll records before any row is removed from the
    active files.
    """
    os.makedirs(output_dir, exist_ok=True)
    issues: list[SeparationIssue] = []

    # ---- 1. Read Separation file -------------------------------------------
    sep_df = load_excel_smart(separation_path)
    sep_id_col = find_id_col(sep_df)
    sep_name_col = find_col(sep_df, POSSIBLE_NAME_COLS)
    sep_date_col = find_col(sep_df, POSSIBLE_EXIT_DATE_COLS)
    sep_reason_col = find_col(sep_df, POSSIBLE_REASON_COLS)

    missing_cols = [
        label for label, col in [
            ("Employee ID", sep_id_col), ("Employee Name", sep_name_col),
            ("Date of Exit", sep_date_col), ("Reason", sep_reason_col),
        ] if col is None
    ]
    if missing_cols:
        raise ValueError(
            f"Employee Separation Excel is missing required column(s): {', '.join(missing_cols)}"
        )

    sep_df["_emp_id"] = sep_df[sep_id_col].apply(normalize_id)
    sep_df = sep_df[sep_df["_emp_id"] != ""].reset_index(drop=True)
    if sep_df.empty:
        raise ValueError("Employee Separation Excel contains no valid Employee ID rows.")

    # ---- 2. Load Master / Attendance / Monthly Payroll ---------------------
    master_df = load_excel_smart(master_path, sheet_name=master_sheet)
    master_id_col = find_id_col(master_df)
    if master_id_col is None:
        raise ValueError("Could not find an Employee ID column in the Master Excel.")
    master_df["_emp_id"] = master_df[master_id_col].apply(normalize_id)

    attendance_df = load_excel_smart(attendance_path)
    att_id_col = find_id_col(attendance_df)
    att_lop_col = find_col(attendance_df, POSSIBLE_LOP_COLS)
    if att_id_col is not None:
        attendance_df["_emp_id"] = attendance_df[att_id_col].apply(normalize_id)
    else:
        attendance_df["_emp_id"] = ""

    lop_by_id: dict[str, float] = {}
    if att_id_col is not None and att_lop_col is not None:
        for _, r in attendance_df.iterrows():
            eid = r["_emp_id"]
            if eid:
                lop_by_id[eid] = lop_by_id.get(eid, 0.0) + safe_get(r, att_lop_col)

    monthly_df = load_excel_smart(monthly_path)
    monthly_id_col = find_id_col(monthly_df)
    if monthly_id_col is None:
        raise ValueError("Could not find an Employee ID column in the Monthly Payroll Excel.")
    monthly_df["_emp_id"] = monthly_df[monthly_id_col].apply(normalize_id)
    monthly_name_col = find_col(monthly_df, POSSIBLE_NAME_COLS)

    monthly_cols = {comp: find_col(monthly_df, aliases) for comp, aliases in COMPONENT_ALIASES.items()}
    monthly_by_id = {
        row["_emp_id"]: row for _, row in monthly_df.iterrows() if row["_emp_id"]
    }
    master_ids = set(master_df["_emp_id"])
    attendance_ids = set(attendance_df["_emp_id"]) if att_id_col is not None else set()

    # ---- 3. Compute settlement per separated employee -----------------------
    records = []
    processed_ids: list[str] = []

    for _, srow in sep_df.iterrows():
        emp_id = srow["_emp_id"]
        emp_name = safe_get_str(srow, sep_name_col)
        reason = safe_get_str(srow, sep_reason_col)
        raw_date = srow[sep_date_col]

        date_of_exit = pd.to_datetime(raw_date, errors="coerce", dayfirst=True)
        if pd.isna(date_of_exit):
            issues.append(SeparationIssue(emp_id, emp_name, f"Invalid Date of Exit: {raw_date!r} — employee skipped."))
            continue

        if emp_id not in master_ids:
            issues.append(SeparationIssue(emp_id, emp_name, "Employee ID not found in Master Excel."))
        if att_id_col is not None and emp_id not in attendance_ids:
            issues.append(SeparationIssue(emp_id, emp_name, "Employee ID not found in Attendance Excel (LOP treated as 0)."))

        monthly_row = monthly_by_id.get(emp_id)
        if monthly_row is None:
            issues.append(SeparationIssue(
                emp_id, emp_name,
                "Employee ID not found in Monthly Payroll Excel — settlement could NOT be calculated for this employee."
            ))
            continue  # cannot compute a settlement without source salary data

        if not emp_name and monthly_name_col:
            emp_name = safe_get_str(monthly_row, monthly_name_col)

        lop_days = lop_by_id.get(emp_id, 0.0)

        record = compute_settlement_row(
            employee_id=emp_id,
            employee_name=emp_name,
            date_of_exit=date_of_exit,
            reason=reason,
            monthly_row=monthly_row,
            monthly_cols=monthly_cols,
            lop_days=lop_days,
            pf_rate=pf_rate,
            pf_cap=pf_cap,
        )

        # Carry payslip-critical fields from Monthly Payroll into settlement
        if monthly_row is not None:
            for field_label, aliases in [
                ("PAN",                ["pan"]),
                ("Bank Account Number", ["bank account number", "bank account no", "account number"]),
                ("Bank Name",          ["bank name", "bank"]),
                ("UAN",                ["uan", "uan number", "uan no"]),
                ("EPF Number",         ["epf number", "epf no", "pf number", "member id"]),
            ]:
                col = find_col(monthly_df, aliases)
                record[field_label] = safe_get_str(monthly_row, col) if col else ""

        records.append(record)
        processed_ids.append(emp_id)

    if not records:
        issues.append(SeparationIssue("-", "-", "No settlement records could be generated. Check that the Separation file's Employee IDs exist in Monthly Payroll."))

    settlement_df = pd.DataFrame(records, columns=SETTLEMENT_COLUMN_ORDER) if records else \
        pd.DataFrame(columns=SETTLEMENT_COLUMN_ORDER)

    # ---- 4. Remove separated employees from the active files ---------------
    processed_id_set = set(processed_ids)

    updated_master_df = master_df[~master_df["_emp_id"].isin(processed_id_set)].drop(columns=["_emp_id"])
    updated_attendance_df = attendance_df[~attendance_df["_emp_id"].isin(processed_id_set)].drop(columns=["_emp_id"]) \
        if att_id_col is not None else attendance_df.drop(columns=["_emp_id"], errors="ignore")
    updated_monthly_df = monthly_df[~monthly_df["_emp_id"].isin(processed_id_set)].drop(columns=["_emp_id"])

    # Restore original (human-readable) column casing where we can, by
    # re-titling lower-cased headers back to Title Case for presentation.
    def _prettify_columns(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df.columns = [str(c).strip().title() if str(c).strip() else c for c in df.columns]
        return df

    # ---- 5. Write output files ----------------------------------------------
    settlement_path = os.path.join(output_dir, "Employee_Separation_Settlement.xlsx")
    updated_master_path = os.path.join(output_dir, "Updated_Master.xlsx")
    updated_attendance_path = os.path.join(output_dir, "Updated_Attendance.xlsx")
    updated_monthly_path = os.path.join(output_dir, "Updated_Monthly.xlsx")

    issues_df = pd.DataFrame(
        [{"Employee ID": i.employee_id, "Employee Name": i.employee_name, "Issue": i.issue} for i in issues]
    )

    write_excel(
        settlement_df, settlement_path, sheet_name="Settlement",
        money_cols=MONEY_COLUMNS, bold_cols={"Inclusion Total", "Exclusion Total", "Gross", "Net Salary"},
        extra_sheets={"Issues": issues_df} if not issues_df.empty else None,
    )
    write_excel(_prettify_columns(updated_master_df), updated_master_path, sheet_name=master_sheet)
    write_excel(_prettify_columns(updated_attendance_df), updated_attendance_path, sheet_name="Attendance")
    write_excel(_prettify_columns(updated_monthly_df), updated_monthly_path, sheet_name="Monthly Payroll")

    return SeparationRunResult(
        settlement_path=settlement_path,
        updated_master_path=updated_master_path,
        updated_attendance_path=updated_attendance_path,
        updated_monthly_path=updated_monthly_path,
        processed_count=len(records),
        skipped_count=len(sep_df) - len(records),
        issues=issues,
    )
