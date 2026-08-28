"""
vpf_4.py

VPF (Voluntary Provident Fund) processing for Page 4's "Any VPF?" upload.

Business rules (do not change without updating the caller):

  - The VPF file arrives bundled with the Monthly Excel upload (the
    frontend already sends `vpf_file` alongside `monthly_excel` in the
    same request to /api/upload-monthly -- see
    Modules/module_4_monthlques.py's collectPayrollFormData()/index.html).
    Unlike Promotion/Increment (which apply something to Master
    immediately at Page 4 Continue, before Monthly exists), VPF has
    nothing meaningful to do until Monthly exists -- Master here is only
    ever a read-only fallback for Basic Pay -- so there is no separate
    "Master phase" route and no pending-session hand-off. process_vpf()
    below runs once, in a single pass, exactly like
    sales_commission_4.calculate_sales_commission().
  - Every row in the VPF file is processed (not just the first).
  - VPF header row detection: the row containing both "Code" and
    "Employee Name" (case-insensitive), scanned like the rest of this
    app's header detection (header_map()/get_col() from increment_4.py).
  - Required VPF columns: Code, Employee Name, UAN (aliases: "UAN
    Number"/"UAN No"/"UAN"), VPF Percentage (aliases: "VPF
    Percentage"/"VPF Percent"/"VPF %"/"VPF"). Missing any of these raises
    a clear, specific error identifying which column is missing.
  - Percentage validation, in order: not numeric -> "Invalid VPF
    percentage" (invalid); < 0 -> "VPF cannot be negative" (rejected);
    > MAX_VPF_PERCENT (88.0) -> "VPF percentage is greater than 88%"
    (rejected). These do not stop processing of the remaining employees.
  - Employee matching: Code, then Employee Name, against the Monthly
    workbook (never row-index). An employee not found in Monthly is
    recorded as not-found and skipped (nowhere to write VPF columns for
    them) -- Master is never used to decide *whether* an employee exists,
    only as a fallback *value* source once a Monthly row is already
    matched (see PF Basic Wage below). Master's own matching (Code, then
    Employee Name, then UAN) is only used for that fallback lookup.
  - PF Basic Wage, in order: (1) Monthly's own Basic Pay cell, if it is a
    plain number (not a formula, not blank/non-numeric); (2) Fixed Gross
    (Monthly) x 51%, rounded 2dp, if Fixed Gross is itself a plain
    number; (3) Basic Pay from Master. If none of these produce a value
    > 0, the employee is invalid: "PF Basic Wage could not be
    calculated". A formula cell is deliberately treated as unavailable
    here, not evaluated -- this mirrors the original standalone VPF
    tool's own behavior and is a distinct rule from Gross/Exclusion
    Total below, which explicitly DO need live formula evaluation.
  - VPF Amount = PF Basic Wage x VPF Percentage / 100, rounded 2dp.
  - Existing Gross, in order: (1) an explicit "Gross"/"Gross Amount"
    column in Monthly, if present and a plain number; (2) Inclusion Total
    + Exclusion Total (Monthly's own named columns -- this org's real
    template already defines these as SUM(inclusion range)/SUM(exclusion
    range), i.e. the "inclusion columns 14-19"/"exclusion columns 22-32"
    the original tool operated on; live-evaluated via
    excel_formula_recalc.resolve_live_value() since these genuinely are
    formulas here and must reflect whatever Promotion/Increment already
    wrote earlier in this same request); (3) as a last resort if neither
    named Inclusion/Exclusion Total column exists at all, the literal
    positional column ranges 14-19 (inclusion) / 22-32 (exclusion),
    matching the original tool's own column layout.
  - updated_gross = round(existing_gross - vpf_amount, 2), floored at 0.
  - Existing Deduction Total, read-only (VPF never writes it): the
    Monthly "Deduction Total"/"Total Deductions" column if present
    (live-evaluated if it is a formula), else a best-effort sum of the
    known statutory deduction columns.
  - updated_take_home = round(updated_gross - existing_deduction, 2),
    floored at 0. VPF is already embedded in updated_gross, so it is
    deliberately NOT subtracted again here.
  - Idempotency: reprocessing the same (or a re-uploaded) Monthly file
    must not compound the VPF deduction. A hidden "VPF Base Gross"
    column captures the PRE-VPF Gross the first time VPF runs for an
    employee; every run (including later ones) computes updated_gross
    from that stored baseline, never from Gross/Take Home cells that a
    prior VPF run may have already reduced.
  - Output columns "VPF Amount", "VPF Percentage" (plus the internal
    "VPF Base Gross" bookkeeping column) are created once if missing and
    reused otherwise -- never duplicated. "VPF Amount" deliberately
    reuses the pre-existing "VPF Amount" placeholder column that already
    flows through module_6_pfmode.py/module_9_download.py (always 0.0
    until now, since nothing had ever written to it), rather than
    introducing a second, differently-named amount column. No "VPF
    Status" column is written to the Wage Sheet -- "VPF Amount" is the
    only VPF result the Wage Sheet needs.
  - "VPF Summary" worksheet: recreated (cleared and rebuilt) every run,
    containing every successfully processed employee, never just the
    first.
"""

import io
import sys

import openpyxl

from increment_4 import (
    header_map,
    get_col,
    clean_code,
    number,
    build_code_map,
    force_recalculation,
    _find_dataframe_column,
)
from excel_formula_recalc import resolve_live_value


MAX_VPF_PERCENT = 88.0

CODE_COLUMN_ALIASES = ["Code"]
NAME_COLUMN_ALIASES = ["Employee Name"]
UAN_COLUMN_ALIASES = ["UAN Number", "UAN No", "UAN"]
PERCENT_COLUMN_ALIASES = ["VPF Percentage", "VPF Percent", "VPF %", "VPF"]

VPF_AMOUNT_COLUMN = "VPF Amount"
VPF_PERCENT_COLUMN = "VPF Percentage"
VPF_BASE_GROSS_COLUMN = "VPF Base Gross"

VPF_SUMMARY_SHEET_NAME = "VPF Summary"
VPF_SUMMARY_HEADERS = [
    "Employee Name", "Code", "UAN", "PF Basic Wage", "VPF %", "VPF Amount",
    "Old Gross", "Updated Gross", "Old Take Home", "Updated Take Home",
]

# Monthly's own named Inclusion/Exclusion Total columns already SUM these
# exact ranges in this org's real template -- kept only as a last-resort
# fallback for a Monthly file where those named columns don't exist at
# all (see module docstring).
_INCLUSION_COLUMN_RANGE = (14, 19)
_EXCLUSION_COLUMN_RANGE = (22, 32)

DEDUCTION_COMPONENT_ALIASES = [
    "Employer Esi 3.25%", "Gratuity 4.81%", "Employee EPF 12%",
    "Employee ESI .75%", "Professional Tax", "LWF",
]


def _get_first_col(headers, aliases):
    for alias in aliases:
        col = get_col(headers, alias)
        if col is not None:
            return col
    return None


def _normalize_text(value):
    """None -> "", else stringified/stripped/collapsed-whitespace/upper."""
    if value is None:
        return ""
    text = " ".join(str(value).strip().split())
    return text.upper()


def _normalize_uan(value):
    """Strip whitespace, drop a leading apostrophe (Excel text-marker) and
    a trailing ".0" (float-coerced integer), keep only digits."""
    if value is None:
        return ""
    text = str(value).strip()
    if text.startswith("'"):
        text = text[1:]
    if text.endswith(".0"):
        text = text[:-2]
    return "".join(ch for ch in text if ch.isdigit())


def _is_formula_cell(cell):
    value = cell.value
    return isinstance(value, str) and value.strip().startswith("=")


def _find_data_worksheet(wb):
    """Return the first worksheet with a 'Code' header, falling back to
    the active sheet. Mirrors promotion_4.py's own helper of the same
    name. Without this, a Monthly workbook whose active tab was left on
    a previously-generated report/summary sheet -- e.g. this same
    module's own "VPF Summary" sheet, or Increment's report sheet, if
    someone opened the downloaded file in Excel, clicked that tab, and
    re-uploaded it -- would be read via wb.active as having no Code
    column at all, even though the real data sheet is right there."""
    for ws in wb.worksheets:
        if get_col(header_map(ws), "Code") is not None:
            return ws
    return wb.active


def _find_vpf_header_row(wb):
    """Locate the worksheet and header row containing both "Code" and
    "Employee Name" (case-insensitive), scanned across every worksheet
    in the VPF workbook -- not just the active one, for the same reason
    as _find_data_worksheet() above -- rather than assumed to be row 1
    of whatever sheet happens to be active. Falls back to the active
    sheet, row 1, if no such row is found anywhere."""
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 20) + 1):
            row_values = {
                _normalize_text(ws.cell(r, c).value)
                for c in range(1, ws.max_column + 1)
                if ws.cell(r, c).value is not None
            }
            if "CODE" in row_values and "EMPLOYEE NAME" in row_values:
                return ws, r
    return wb.active, 1


def _header_map_at_row(ws, header_row):
    """Same shape as increment_4.header_map() (header text, lowercased ->
    list of column numbers, for get_col()'s occurrence support), but
    built from an arbitrary detected header row instead of always row 1."""
    result = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(header_row, col).value
        if value is None:
            continue
        key = str(value).strip().lower()
        result.setdefault(key, []).append(col)
    return result


def _load_vpf_rows(vpf_file_content):
    """Parse every employee row out of the VPF workbook and validate
    percentages. Returns (valid_rows, invalid_records, rejected_records):
      valid_rows       -- [{code, employee_name, uan, percentage}, ...]
      invalid_records  -- [{code, employee_name, reason: "Invalid VPF percentage"}, ...]
      rejected_records -- [{code, employee_name, reason: "VPF cannot be negative" | "VPF percentage is greater than 88%"}, ...]
    Raises ValueError if the VPF file has no Code/Employee Name/UAN/VPF
    Percentage column, or contains no rows at all.
    """
    if not vpf_file_content:
        raise ValueError("VPF file was not uploaded.")

    wb = openpyxl.load_workbook(io.BytesIO(vpf_file_content), data_only=False, keep_links=True)
    ws, header_row = _find_vpf_header_row(wb)
    headers = _header_map_at_row(ws, header_row)

    code_col = _get_first_col(headers, CODE_COLUMN_ALIASES)
    if code_col is None:
        raise ValueError("Code column not found in VPF Excel.")
    name_col = _get_first_col(headers, NAME_COLUMN_ALIASES)
    if name_col is None:
        raise ValueError("Employee Name column not found in VPF Excel.")
    uan_col = _get_first_col(headers, UAN_COLUMN_ALIASES)
    if uan_col is None:
        raise ValueError("UAN Number column not found in VPF Excel.")
    percent_col = _get_first_col(headers, PERCENT_COLUMN_ALIASES)
    if percent_col is None:
        raise ValueError("VPF Percentage column not found in VPF Excel.")

    valid_rows = []
    invalid_records = []
    rejected_records = []

    for r in range(header_row + 1, ws.max_row + 1):
        code = clean_code(ws.cell(r, code_col).value)
        if not code:
            continue

        employee_name = _normalize_text(ws.cell(r, name_col).value)
        uan = _normalize_uan(ws.cell(r, uan_col).value)
        raw_percent = ws.cell(r, percent_col).value

        try:
            percentage = float(raw_percent)
        except (TypeError, ValueError):
            invalid_records.append({
                "code": code, "employee_name": employee_name,
                "reason": "Invalid VPF percentage",
            })
            continue

        if percentage < 0:
            rejected_records.append({
                "code": code, "employee_name": employee_name,
                "reason": "VPF cannot be negative",
            })
            continue

        if percentage > MAX_VPF_PERCENT:
            rejected_records.append({
                "code": code, "employee_name": employee_name,
                "reason": "VPF percentage is greater than 88%",
            })
            continue

        valid_rows.append({
            "code": code, "employee_name": employee_name,
            "uan": uan, "percentage": percentage,
        })

    if not (valid_rows or invalid_records or rejected_records):
        raise ValueError("No VPF records were found.")

    return valid_rows, invalid_records, rejected_records


def _build_master_lookup(master_df, code_column):
    """code/name/uan (normalized) -> row dict, for the Basic-Pay-value
    fallback only (never used to decide whether an employee "exists")."""
    if master_df is None or master_df.empty or not code_column:
        return {}, {}, {}

    basic_col = _find_dataframe_column(master_df.columns, "Fixed Basic 51%") \
        or _find_dataframe_column(master_df.columns, "Basic Pay")
    name_col = _find_dataframe_column(master_df.columns, "Employee Name")
    uan_col = _find_dataframe_column(master_df.columns, "UAN No") \
        or _find_dataframe_column(master_df.columns, "UAN Number") \
        or _find_dataframe_column(master_df.columns, "UAN")

    by_code, by_name, by_uan = {}, {}, {}
    for _, row in master_df.iterrows():
        basic_value = None
        if basic_col is not None:
            try:
                basic_value = float(row[basic_col])
            except (TypeError, ValueError):
                basic_value = None

        code = clean_code(row.get(code_column))
        if code:
            by_code.setdefault(code, basic_value)
        if name_col is not None:
            name = _normalize_text(row.get(name_col))
            if name:
                by_name.setdefault(name, basic_value)
        if uan_col is not None:
            uan = _normalize_uan(row.get(uan_col))
            if uan:
                by_uan.setdefault(uan, basic_value)
    return by_code, by_name, by_uan


def _pf_basic_wage(ws, row, basic_pay_col, fixed_gross_col, code, name, uan,
                    master_by_code, master_by_name, master_by_uan):
    """PF Basic Wage fallback chain (see module docstring). Returns
    (value_or_None, source_label)."""
    if basic_pay_col:
        cell = ws.cell(row, basic_pay_col)
        if not _is_formula_cell(cell):
            try:
                value = float(cell.value)
                if value:
                    return round(value, 2), "Monthly Basic Pay"
            except (TypeError, ValueError):
                pass

    if fixed_gross_col:
        cell = ws.cell(row, fixed_gross_col)
        if not _is_formula_cell(cell):
            try:
                gross_value = float(cell.value)
                if gross_value:
                    return round(gross_value * 0.51, 2), "Fixed Gross x 51%"
            except (TypeError, ValueError):
                pass

    for lookup, key in ((master_by_code, code), (master_by_name, name), (master_by_uan, uan)):
        if key and key in lookup and lookup[key]:
            return round(float(lookup[key]), 2), "Master Basic Pay"

    return None, None


def _existing_gross(ws, row, headers, live_cache):
    """(see module docstring's "Existing Gross" rule)."""
    gross_col = _get_first_col(headers, ["Gross", "Gross Amount"])
    if gross_col:
        cell = ws.cell(row, gross_col)
        if not _is_formula_cell(cell):
            try:
                value = float(cell.value)
                if value:
                    return round(value, 2)
            except (TypeError, ValueError):
                pass

    inclusion_col = get_col(headers, "Inclusion Total")
    exclusion_col = get_col(headers, "Exclusion Total")
    if inclusion_col and exclusion_col:
        inclusion = resolve_live_value(ws, row, inclusion_col, live_cache)
        exclusion = resolve_live_value(ws, row, exclusion_col, live_cache)
        return round(float(inclusion) + float(exclusion), 2)

    # Last resort: literal column ranges, matching the original tool.
    inclusion = sum(
        resolve_live_value(ws, row, c, live_cache)
        for c in range(_INCLUSION_COLUMN_RANGE[0], _INCLUSION_COLUMN_RANGE[1] + 1)
    )
    exclusion = sum(
        resolve_live_value(ws, row, c, live_cache)
        for c in range(_EXCLUSION_COLUMN_RANGE[0], _EXCLUSION_COLUMN_RANGE[1] + 1)
    )
    return round(float(inclusion) + float(exclusion), 2)


def _existing_deduction(ws, row, headers, live_cache):
    """Read-only Deduction Total (see module docstring)."""
    deduction_col = _get_first_col(headers, ["Deduction Total", "Total Deductions"])
    if deduction_col:
        return round(float(resolve_live_value(ws, row, deduction_col, live_cache)), 2)

    total = 0.0
    for alias in DEDUCTION_COMPONENT_ALIASES:
        col = get_col(headers, alias)
        if col:
            total += float(resolve_live_value(ws, row, col, live_cache))
    return round(total, 2)


def _ensure_vpf_columns(ws, headers):
    """Find-or-create the VPF output columns, idempotently (Section on
    duplicate-column prevention). No "VPF Status" column is created --
    "VPF Amount" is the only VPF result the Wage Sheet needs."""
    cols = {}
    for name in (VPF_AMOUNT_COLUMN, VPF_PERCENT_COLUMN, VPF_BASE_GROSS_COLUMN):
        col = get_col(headers, name)
        if col is None:
            col = ws.max_column + 1
            ws.cell(1, col).value = name
            headers.setdefault(name.strip().lower(), []).append(col)
        cols[name] = col
    return cols


def _rebuild_vpf_summary(wb, summary_rows):
    """Clear-and-rebuild the VPF Summary worksheet (never appended to)."""
    if VPF_SUMMARY_SHEET_NAME in wb.sheetnames:
        wb.remove(wb[VPF_SUMMARY_SHEET_NAME])
    ws_summary = wb.create_sheet(VPF_SUMMARY_SHEET_NAME)
    ws_summary.append(VPF_SUMMARY_HEADERS)
    for row in summary_rows:
        ws_summary.append([
            row["employee_name"], row["code"], row["uan"], row["pf_basic_wage"],
            row["percentage"], row["vpf_amount"], row["old_gross"],
            row["updated_gross"], row["old_take_home"], row["updated_take_home"],
        ])
        for col in (4, 6, 7, 8, 9, 10):
            ws_summary.cell(ws_summary.max_row, col).number_format = "#,##0.00"
        ws_summary.cell(ws_summary.max_row, 5).number_format = "0.00"


def process_vpf(vpf_file_content, master_df, monthly_file_content, master_code_column):
    """
    Process VPF and update the existing Monthly/Wage Sheet. Mirrors
    sales_commission_4.calculate_sales_commission()'s single-pass shape
    (VPF has no meaningful Master-write phase -- see module docstring).

    Returns (updated_monthly_content, summary) where summary is:
        {
            "processed_count", "rejected_count", "not_found_count", "invalid_count",
            "processed_records", "rejected_records", "not_found_records", "invalid_records",
        }
    Raises ValueError with a clear message on any hard failure (missing
    columns, no rows, etc.) -- never partially saves a broken workbook.
    """
    print("VPF processing started", file=sys.stderr)

    if not monthly_file_content:
        raise ValueError("Monthly file not found.")

    valid_rows, invalid_records, rejected_records = _load_vpf_rows(vpf_file_content)
    print(f"VPF records loaded: valid={len(valid_rows)} invalid={len(invalid_records)} rejected={len(rejected_records)}", file=sys.stderr)

    master_by_code, master_by_name, master_by_uan = _build_master_lookup(master_df, master_code_column)

    wb = openpyxl.load_workbook(io.BytesIO(monthly_file_content), data_only=False, keep_links=True)
    ws = _find_data_worksheet(wb)
    headers = header_map(ws)

    code_col = get_col(headers, "Code")
    if code_col is None:
        raise ValueError("Monthly file does not contain a Code column.")
    name_col = get_col(headers, "Employee Name")
    basic_pay_col = _get_first_col(headers, ["Basic Pay", "Basic Salary"])
    fixed_gross_col = get_col(headers, "Fixed Gross")
    take_home_col = get_col(headers, "Take Home")
    gross_col = _get_first_col(headers, ["Gross", "Gross Amount"])

    vpf_cols = _ensure_vpf_columns(ws, headers)

    code_map = build_code_map(ws)
    name_map = {}
    if name_col:
        for r in range(2, ws.max_row + 1):
            name_key = _normalize_text(ws.cell(r, name_col).value)
            if name_key:
                name_map.setdefault(name_key, r)

    live_cache = {}
    not_found_records = []
    processed_records = []

    for entry in valid_rows:
        code = entry["code"]
        row = code_map.get(code)
        if row is None:
            row = name_map.get(entry["employee_name"])
        if row is None:
            not_found_records.append({
                "code": code, "employee_name": entry["employee_name"],
                "reason": "Employee not found in Monthly Excel",
            })
            print(f"VPF: Employee {code} not found in Monthly.", file=sys.stderr)
            continue

        pf_basic_wage, _source = _pf_basic_wage(
            ws, row, basic_pay_col, fixed_gross_col,
            code, entry["employee_name"], entry["uan"],
            master_by_code, master_by_name, master_by_uan,
        )
        if not pf_basic_wage or pf_basic_wage <= 0:
            invalid_records.append({
                "code": code, "employee_name": entry["employee_name"],
                "reason": "PF Basic Wage could not be calculated",
            })
            continue

        vpf_amount = round(pf_basic_wage * entry["percentage"] / 100.0, 2)

        # Idempotency: reuse the stored pre-VPF Gross baseline if this
        # employee was already VPF-processed by an earlier run, instead
        # of reading a Gross/Take Home cell a prior run may have already
        # reduced (see module docstring).
        base_gross_cell = ws.cell(row, vpf_cols[VPF_BASE_GROSS_COLUMN])
        try:
            baseline_gross = float(base_gross_cell.value) if base_gross_cell.value not in (None, "") else 0.0
        except (TypeError, ValueError):
            baseline_gross = 0.0
        if not baseline_gross:
            baseline_gross = _existing_gross(ws, row, headers, live_cache)
            base_gross_cell.value = baseline_gross

        existing_deduction = _existing_deduction(ws, row, headers, live_cache)

        updated_gross = round(baseline_gross - vpf_amount, 2)
        if updated_gross < 0:
            updated_gross = 0.0

        old_take_home = round(baseline_gross - existing_deduction, 2)
        if old_take_home < 0:
            old_take_home = 0.0
        updated_take_home = round(updated_gross - existing_deduction, 2)
        if updated_take_home < 0:
            updated_take_home = 0.0

        ws.cell(row, vpf_cols[VPF_AMOUNT_COLUMN]).value = vpf_amount
        ws.cell(row, vpf_cols[VPF_AMOUNT_COLUMN]).number_format = "#,##0.00"
        ws.cell(row, vpf_cols[VPF_PERCENT_COLUMN]).value = entry["percentage"]
        ws.cell(row, vpf_cols[VPF_PERCENT_COLUMN]).number_format = "0.00"

        if gross_col:
            ws.cell(row, gross_col).value = updated_gross
            ws.cell(row, gross_col).number_format = "#,##0.00"
        if take_home_col:
            ws.cell(row, take_home_col).value = updated_take_home
            ws.cell(row, take_home_col).number_format = "#,##0.00"

        processed_records.append({
            "code": code, "employee_name": entry["employee_name"], "uan": entry["uan"],
            "pf_basic_wage": pf_basic_wage, "percentage": entry["percentage"],
            "vpf_amount": vpf_amount, "old_gross": baseline_gross,
            "updated_gross": updated_gross, "old_take_home": old_take_home,
            "updated_take_home": updated_take_home,
        })
        print(f"VPF employee matched: {code} | VPF amount: {vpf_amount}", file=sys.stderr)

    _rebuild_vpf_summary(wb, processed_records)
    force_recalculation(wb)

    output_io = io.BytesIO()
    wb.save(output_io)
    output_io.seek(0)
    updated_monthly_content = output_io.getvalue()

    # --- Write-back verification: re-open the just-saved bytes (a fresh
    # parse, not the in-memory `wb` that did the writing) and confirm
    # "VPF Amount" actually landed for every processed employee, rather
    # than trusting that wb.save() completing without an exception means
    # the value reached the saved file. Mirrors the same post-save
    # reopen-and-verify pattern module_4_monthlques.py already uses for
    # "Commission Amount". A mismatch here means the write genuinely
    # failed (wrong sheet, wrong column, save issue) -- that must be a
    # hard error, not a silently wrong "completed" summary.
    verify_wb = openpyxl.load_workbook(io.BytesIO(updated_monthly_content), data_only=False, keep_links=True)
    verify_ws = _find_data_worksheet(verify_wb)
    verify_headers = header_map(verify_ws)
    verify_amount_col = get_col(verify_headers, VPF_AMOUNT_COLUMN)
    verify_code_map = build_code_map(verify_ws)
    write_back_failures = []
    for record in processed_records:
        code = record["code"]
        expected = round(record["vpf_amount"], 2)
        row = verify_code_map.get(code)
        actual = None
        if row and verify_amount_col:
            try:
                actual = round(float(verify_ws.cell(row, verify_amount_col).value), 2)
            except (TypeError, ValueError):
                actual = None
        ok = actual is not None and abs(actual - expected) < 0.01
        print(
            f"VPF write-back check: {code} | Calculated VPF: {expected:.2f} | "
            f"Wage Sheet {VPF_AMOUNT_COLUMN}: {actual if actual is not None else 'MISSING'} | "
            f"Update successful: {'YES' if ok else 'NO'}",
            file=sys.stderr,
        )
        if not ok:
            write_back_failures.append(code)
    if write_back_failures:
        raise ValueError(
            f"VPF write-back verification failed for employee(s) {write_back_failures}: "
            f"the calculated VPF Amount did not land in the saved Monthly file's "
            f"'{VPF_AMOUNT_COLUMN}' column. No output was returned."
        )

    summary = {
        "processed_count": len(processed_records),
        "rejected_count": len(rejected_records),
        "not_found_count": len(not_found_records),
        "invalid_count": len(invalid_records),
        "processed_records": processed_records,
        "rejected_records": rejected_records,
        "not_found_records": not_found_records,
        "invalid_records": invalid_records,
    }
    print(
        f"VPF processing completed. processed={summary['processed_count']} "
        f"rejected={summary['rejected_count']} not_found={summary['not_found_count']} "
        f"invalid={summary['invalid_count']}",
        file=sys.stderr,
    )

    return updated_monthly_content, summary
