import copy
import os
import sys
from tkinter import Tk, filedialog, messagebox, simpledialog

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from excel_formula_recalc import build_raw_header_to_sheet_col, recalculate_formula_columns


def resolve_month_days_column(columns):
    """Find the attendance file's LOP-proration denominator column, checking
    aliases in PRIORITY order (most specific first) instead of whichever
    column happens to sit first in the file.

    'Month Days' is the actual calendar-days-in-the-cycle figure the LOP
    formula divides by (New Amount = Monthly Amount - (Monthly Amount /
    Total Days x LOP Days)). 'Payable Days' is a DIFFERENT, generally
    smaller figure (paid/working days for the cycle, e.g. calendar days
    minus weekly offs) that some attendance templates also carry as its
    own, separate column alongside 'Month Days'.

    The previous single `next(... in {a, b, c, d} ...)` scan checked every
    alias at once in FILE COLUMN ORDER, so whichever of 'Month Days' /
    'Payable Days' happened to appear first in the sheet silently won.
    Verified live against a real attendance file that has both: 'Payable
    Days' sits earlier in the sheet at 27, 'Month Days' sits later at 31
    (matching the org's own Page 7 LOP reference) -- the old scan picked
    27, shrinking every LOP-adjusted component (and Inclusion/Exclusion/
    Gross/Net Salary) far more than the org's own reference intended.
    Checking narrower, more specific aliases FIRST across every column
    before ever falling back to the broader 'payable days' alias fixes
    that regardless of which column physically comes first in the file.
    """
    alias_priority = [
        ['month days', 'month_days'],
        ['working days in month'],
        ['payable days'],
    ]
    normalized = {_canonical_header(c): c for c in columns}
    for aliases in alias_priority:
        for alias in aliases:
            if alias in normalized:
                return normalized[alias]
    return None


def normalize_header_name(value):
    if value is None:
        return ""
    return str(value).strip().lower().replace("\u00a0", " ")


def _canonical_header(value):
    """Case/whitespace-insensitive header key: strips, lowercases, replaces
    non-breaking spaces, and collapses any run of internal whitespace to a
    single space -- mirrors increment_4._find_dataframe_column()'s own
    normalization (" ".join(str(x).strip().lower().split())), so a header
    like "LOP  Days" (double space) or "Lop Days\u00a0" still matches
    "LOP Days" the same way a DataFrame-column lookup elsewhere in this app
    already tolerates that class of formatting difference."""
    return " ".join(normalize_header_name(value).split())


# Employee-code header aliases an Attendance file's real ID column can use --
# mirrors Modules/module_4_monthlques.py's own POSSIBLE_ID_COLS (kept as an
# independent copy here to avoid this module depending on Modules/*, which
# pulls in Flask app wiring this standalone file has no business importing).
# Used by read_attendance_dataframe()'s find_header_row() below: that used to
# only recognize a row as the header row when one of its cells was the exact
# bare word "code", so an Attendance file whose ID column is genuinely
# labelled "Employee Code" (or any of these other common aliases) never
# matched at all -- find_header_row() silently fell back to treating row 0
# as the header (almost always a blank/title row on a real template, see
# Sample/Attendance.xlsx), producing empty/garbage column names and making
# EVERY downstream column lookup (Code, LOP Days, Month Days) fail at once.
# That surfaced as "Attendance file must contain an 'LOP Days' column" --
# the first of those checks to run -- even though the real LOP column was
# named LOP/LOP Days/etc. exactly as expected; the header row itself was
# just never found.
_ATTENDANCE_ID_HEADER_ALIASES = {
    'code', 'employee code', 'emp code', 'employee id', 'emp id', 'id',
    'empid', 'employee_id', 'staff id', 'staff_id', 'employee no',
    'employee_no', 'emp no', 'emp_no', 'token no', 'token_no',
}


def has_lop_days_column_in_sheet8(attendance_file):
    """Return True when Sheet 8 contains a trimmed, case-insensitive LOP Days header."""
    if not attendance_file or not os.path.exists(attendance_file):
        return False

    try:
        workbook = load_workbook(attendance_file, read_only=True, data_only=True)
    except Exception:
        return False

    try:
        if len(workbook.sheetnames) < 8:
            return False

        sheet = workbook[workbook.sheetnames[7]]
        first_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
        normalized_headers = [normalize_header_name(col) for col in first_row if col is not None]
        return any(header == "lop days" for header in normalized_headers)
    except Exception:
        return False
    finally:
        try:
            workbook.close()
        except Exception:
            pass


def detect_pf_rate_from_headers(headers):
    normalized_headers = [normalize_header_name(h) for h in headers]
    if any("pf 10" in h or "10%" in h or "10" in h and "pf" in h for h in normalized_headers):
        return 0.10
    if any("pf 12" in h or "12%" in h or "12" in h and "pf" in h for h in normalized_headers):
        return 0.12
    return 0.12


def validate_required_columns(headers):
    required_aliases = {
        "Code": ["code", "employee code", "emp code", "employee id", "emp id"],
        "LOP Days": ["lop days", "lop", "loss of pay"],
        "Month Days": ["month days", "working days", "payable days", "total days"],
        "Employee Name": ["employee name", "emp name", "name"],
        "Basic Pay": ["basic pay", "basic salary", "basic"],
        "Employee PF": ["employee epf 12%", "employee pf 12%", "employee pf 10%", "employee epf 10%", "pf amount", "pf"],
        "Deduction Total": ["deduction total", "total deduction"],
    }
    normalized_headers = {normalize_header_name(h): h for h in headers}
    missing = []
    for display_name, aliases in required_aliases.items():
        if not any(normalize_header_name(alias) in normalized_headers for alias in aliases):
            missing.append(display_name)
    return missing


def resolve_header(headers, candidates):
    normalized_headers = {normalize_header_name(name): name for name in headers}
    for candidate in candidates:
        if normalize_header_name(candidate) in normalized_headers:
            return normalized_headers[normalize_header_name(candidate)]
    return None


def find_header_row(sheet, required_aliases):
    max_rows = min(15, sheet.max_row)
    for row_idx in range(1, max_rows + 1):
        values = []
        for col_idx in range(1, sheet.max_column + 1):
            value = sheet.cell(row=row_idx, column=col_idx).value
            values.append(normalize_header_name(value))
        if any(alias in values for alias in [normalize_header_name(alias) for alias in required_aliases]):
            return row_idx
    return 1


def find_sheet_with_required_headers(workbook, required_aliases):
    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        header_row = find_header_row(sheet, required_aliases)
        if header_row:
            values = []
            for col_idx in range(1, sheet.max_column + 1):
                value = sheet.cell(row=header_row, column=col_idx).value
                values.append(normalize_header_name(value))
            if any(alias in values for alias in [normalize_header_name(alias) for alias in required_aliases]):
                return sheet_name
    return workbook.active.title


def number_value(value):
    if value is None:
        return 0.0
    if isinstance(value, str):
        value = value.strip()
        if value.startswith("=") or value == "":
            return 0.0
        value = value.replace(",", "")
    else:
        # A blank/unset Excel cell (or a formula cell that couldn't be
        # recalculated) comes through as float NaN, not None. NaN is
        # truthy in Python, so the `float(value or 0)` fallback below would
        # evaluate `nan or 0` to `nan` itself instead of falling through to
        # 0 -- silently poisoning every sum it's added into (e.g. LOP
        # proration's `total_lop_deduction`) with NaN. Treat it as missing,
        # same as None, and coerce to 0.0 here instead.
        try:
            if pd.isna(value):
                return 0.0
        except (TypeError, ValueError):
            pass
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def normalize_id(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none", "null", "<na>", "<null>", "na", "n/a"}:
        return ""
    if s.endswith('.0') and s[:-2].replace(' ', '').isdigit():
        s = s[:-2]
    s = s.replace('\u200b', '').replace('\u200c', '').replace('\u200d', '')
    s = s.strip().upper()
    try:
        if s.replace(' ', '').replace(',', '').replace('-', '').isdigit():
            return str(int(float(s.replace(',', '').replace('-', '').replace(' ', ''))))
    except ValueError:
        pass
    return s


def read_cell_value(ws, row_idx, col_idx, ws_values=None):
    cell = ws.cell(row=row_idx, column=col_idx)
    if cell.data_type == "f" and ws_values is not None:
        return ws_values.cell(row=row_idx, column=col_idx).value
    return cell.value


def set_cell_value_preserving_format(cell, value):
    original_font = copy.copy(cell.font)
    original_fill = copy.copy(cell.fill)
    original_alignment = copy.copy(cell.alignment)
    original_border = copy.copy(cell.border)
    original_number_format = cell.number_format
    cell.value = value
    cell.number_format = original_number_format
    cell.font = original_font
    cell.fill = original_fill
    cell.alignment = original_alignment
    cell.border = original_border
    return True


def calculate_pf_amount(basic_pay, pf_rate, mode):
    amount = basic_pay * pf_rate
    if str(mode).strip().lower() in {"mode 1", "1", "mode1"}:
        return round(min(amount, 1800.0), 2)
    return round(amount, 2)


def prompt_configuration(default_pf_rate, default_mode):
    root = Tk()
    root.withdraw()
    pf_rate = simpledialog.askfloat(
        "PF Configuration",
        "Enter PF % (for example 10 or 12):",
        initialvalue=default_pf_rate * 100,
        minvalue=0.0,
        maxvalue=100.0,
    )
    mode = simpledialog.askstring(
        "PF Configuration",
        "Enter PF Mode (1/2/3/4):",
        initialvalue=str(default_mode),
    )
    root.destroy()
    if pf_rate is None or mode is None:
        return None, None
    return pf_rate / 100.0, str(mode).strip() or str(default_mode)


def read_attendance_dataframe(path):
    def normalize_headers(row_values):
        return [str(c).strip() if c is not None else "" for c in row_values]

    def find_header_row(frame):
        for idx in range(min(20, len(frame))):
            values = normalize_headers(frame.iloc[idx].tolist())
            # Any recognized employee-ID header, not just the exact bare
            # word "code" -- see _ATTENDANCE_ID_HEADER_ALIASES's own
            # docstring for the real failure this fixes (an Attendance
            # file whose ID column is genuinely labelled "Employee Code"
            # never matched the old exact-"code"-only check, so the header
            # row was never found at all).
            if any(_canonical_header(v) in _ATTENDANCE_ID_HEADER_ALIASES for v in values):
                return idx, values
        return 0, normalize_headers(frame.iloc[0].tolist())

    is_excel = True
    try:
        df = pd.read_excel(path, header=None)
    except Exception:
        is_excel = False
        try:
            df = pd.read_csv(path, header=None)
        except Exception:
            raise

    if df.empty:
        return df

    header_row_idx, header_values = find_header_row(df)
    data = df.iloc[header_row_idx + 1 :].copy()
    data.columns = header_values

    # Sheet row number for each retained row, captured from data's own
    # (still-original, 0-based) row index before any column filtering
    # below -- column ops never touch the row index, so this stays valid.
    # Needed by the formula-recalculation pass further down to locate the
    # correct worksheet row for each DataFrame row.
    sheet_row_numbers = [int(idx) + 1 for idx in data.index]

    data = data.loc[:, [c for c in data.columns if str(c).strip() != ""]]
    if data.columns.has_duplicates:
        data = data.loc[:, ~data.columns.duplicated()]
    data.columns = [str(c).strip() for c in data.columns]

    # --- Recalculate Fixed-Gross-derived formula columns (Basic Pay, HRA,
    # Conveyance Allowance, Fixed Other Allowance, Inclusion/Exclusion
    # Total) from their live formula text instead of whatever pandas'
    # own read_excel cached. openpyxl (which pandas uses under the hood)
    # never executes formulas, so once Promotion/Increment update Fixed
    # Gross directly while correctly preserving these formulas untouched,
    # nothing else in this pipeline would ever recalculate them -- see
    # excel_formula_recalc.py. Best-effort and Excel-only: any failure
    # (or a CSV source, which has no formulas) just leaves `data` exactly
    # as pandas already read it, same as before this was added.
    if is_excel:
        try:
            if hasattr(path, "seek"):
                path.seek(0)
            wb_values = load_workbook(path, data_only=True)
            if hasattr(path, "seek"):
                path.seek(0)
            wb_formulas = load_workbook(path, data_only=False)
            try:
                sheet_name = wb_values.sheetnames[0]
                recalculate_formula_columns(
                    data,
                    sheet_row_numbers,
                    build_raw_header_to_sheet_col(header_values),
                    wb_values[sheet_name],
                    wb_formulas[sheet_name],
                )
            finally:
                try:
                    wb_values.close()
                    wb_formulas.close()
                except Exception:
                    pass
        except Exception:
            pass

    return data


def apply_provided_lop_logic(wage_sheet, attendance):
    """Apply the LOP calculation to the final Wage Sheet using the current attendance payload."""
    wage_sheet = wage_sheet.copy()
    attendance = attendance.copy()
    attendance.columns = [str(column).strip() for column in attendance.columns]

    required_columns = ['Code', 'LOP Days', 'Month Days']
    code_col = next((c for c in attendance.columns if _canonical_header(c) in {'code', 'employee code', 'emp code', 'employee id', 'emp id', 'employeeid', 'empid'}), None) or 'Code'
    lop_col = next((c for c in attendance.columns if _canonical_header(c) in {'lop days', 'lop_days', 'lop'}), None) or 'LOP Days'
    month_days_col = resolve_month_days_column(attendance.columns) or 'Month Days'

    missing_columns = [column for column in required_columns if column not in attendance.columns and column not in [code_col, lop_col, month_days_col]]
    if missing_columns:
        raise ValueError(f"Attendance file is missing required columns: {', '.join(missing_columns)}")

    attendance = attendance[[code_col, lop_col, month_days_col]].copy()
    attendance = attendance.rename(columns={code_col: 'Code', lop_col: 'LOP Days', month_days_col: 'Month Days'})
    attendance['Code'] = attendance['Code'].astype(str).apply(normalize_id)
    attendance['LOP Days'] = pd.to_numeric(attendance['LOP Days'], errors='coerce').fillna(0)
    attendance['Month Days'] = pd.to_numeric(attendance['Month Days'], errors='coerce').fillna(0)
    attendance = attendance[(attendance['LOP Days'] > 0) & (attendance['Month Days'] > 0)].copy()
    if attendance.empty:
        return wage_sheet, 0, 0

    headers = {str(column).strip(): column for column in wage_sheet.columns}

    def sibling_columns(field_name, primary_column):
        """Every OTHER wage_sheet column that is really the same field under a
        different case/whitespace -- e.g. a lowercase 'inclusion total' left
        over from an earlier Master-file merge, sitting right next to the
        real 'Inclusion Total' this function is about to prorate. `headers`
        above is a strict, case-sensitive string match, so without this a
        duplicate like that never gets read (missing a real, non-zero
        source value) and never gets written (staying stale at its old,
        un-prorated figure while the differently-cased column right next to
        it gets correctly updated) -- and any downstream reader that
        happens to pick the stale duplicate silently sees pre-LOP numbers.
        Verified live: a real Wage Sheet had BOTH 'Inclusion Total'=128376.9
        (correct, LOP-prorated) and 'inclusion total'=222029 (stale,
        pre-LOP) at once.
        """
        field_key = normalize_header_name(field_name)
        return [
            column for column in wage_sheet.columns
            if column != primary_column and normalize_header_name(column) == field_key
        ]

    def read_with_siblings(row_index, field_name):
        """Current value for `field_name`, falling back to a same-field
        duplicate column when the primary one is blank/zero but a sibling
        actually carries the real figure (see sibling_columns() above)."""
        primary_column = headers[field_name]
        value = number_value(wage_sheet.at[row_index, primary_column])
        if value != 0.0:
            return value
        for sibling in sibling_columns(field_name, primary_column):
            sibling_value = number_value(wage_sheet.at[row_index, sibling])
            if sibling_value != 0.0:
                return sibling_value
        return value

    def write_with_siblings(row_index, field_name, value):
        """Write `value` to `field_name`'s primary column AND every same-field
        duplicate column, so no stale duplicate survives this function for a
        row it actually processed (see sibling_columns() above)."""
        primary_column = headers[field_name]
        wage_sheet.at[row_index, primary_column] = value
        for sibling in sibling_columns(field_name, primary_column):
            wage_sheet.at[row_index, sibling] = value

    def read_primary_only(row_index, field_name):
        """Current value for `field_name`'s primary (correctly-cased)
        Monthly-side column ONLY -- no same-field duplicate fallback.

        Unlike read_with_siblings(), this treats a blank/0 primary as the
        real, intended figure. Used for Monthly-side input fields that are
        never re-prorated/re-synced before being read here (Exclusion
        Total's components, Inclusion Total's 'Other Allowance'): a
        same-field duplicate for one of these can be a genuinely stale
        Master-merge remnant rather than a rescue-worthy value, and
        read_with_siblings' fallback was silently resurrecting it.
        Verified live: 'Any Contribution Paid By The Employer To Any
        Pension Or Provident Fund 12%' was blank (0) on the Monthly side
        (correct -- this run's real input) but a lowercase duplicate
        carried a stale 1800 from the Master merge, inflating Exclusion
        Total by exactly that amount -- the same failure mode already
        fixed for Dearness Allowance above, generalized here to every
        exclusion/inclusion component that isn't itself re-prorated (and
        therefore re-synced via write_with_siblings) earlier in this same
        function.
        """
        primary_column = headers[field_name]
        return number_value(wage_sheet.at[row_index, primary_column])

    code_column = headers.get('Code') or next(
        (column for column in wage_sheet.columns if str(column).strip().lower() in {'code', 'employee code', 'emp code', 'employee id', 'emp id', 'employeeid', 'empid'}),
        None,
    )
    if not code_column:
        raise ValueError("Wage Sheet is missing a Code column.")

    prorated = [
        'Basic Pay', 'Dearness Allowance', 'Other Allowance', 'LTA',
        'Leave encashment', 'Daily Allowance', 'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses', 'House Rent Allowance (HRA)',
    ]
    inclusion_cols = [
        'Basic Pay', 'Dearness Allowance', 'Other Allowance', 'LTA',
        'Leave encashment', 'Daily Allowance',
    ]
    exclusion_cols = [
        'Statutory Bonus', 'Value Of House Accomodation',
        'Any Contribution Paid By The Employer To Any Pension Or Provident Fund 12%',
        'Conveyance Allowance', 'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)', 'Any Remuneration Paid Towards Award/ Settlement',
        'Any Overtime Allowance', 'Any Commission',
        'Any Gratuity Payable On The Termination Of Employment',
        'Any Retrenchment Compensation / Retirement Benefit Payable To The Employee Or Any Ex Gratia Payment',
    ]
    # 'Fixed Special Allowance' / 'Fixed Other Allowance' are proportionally
    # shrunk for LOP the same way Basic Pay/HRA/etc are (see
    # `special_allowance_fallback` in the per-row loop below for how the
    # result now also feeds Inclusion Total when needed). They're still kept
    # OUT of `prorated` itself: unlike Basic Pay/HRA/etc, they aren't a
    # column the real Monthly Excel template prorates directly -- they only
    # feed the Wage Sheet's separate, display-only "Special Allowance" column
    # (see module_9_download.build_wage_sheet_dataframe's salary_alias_map,
    # which resolves "Special Allowance" from whichever of these two
    # Master-side columns is actually populated for a given employee/org --
    # verified live: one real employee had 'Fixed Special Allowance'=0 and
    # 'Fixed Other Allowance' non-zero, so only prorating the former left the
    # displayed figure unchanged for LOP).
    #
    # Whether that same prorated figure ALSO belongs inside Inclusion
    # Total/Gross depends on whether the org's actual Monthly-side 'Other
    # Allowance' column already carries it: when Monthly's own 'Other
    # Allowance' is genuinely populated, it's already summed via
    # `inclusion_cols` below and nothing here needs to add anything more.
    # But verified live against a real Page 7 LOP reference: an org whose
    # Monthly-side 'Other Allowance' comes back blank/zero for an employee
    # (the actual money living only in Master's 'Fixed Special
    # Allowance'/'Fixed Other Allowance') had that reference report the
    # Special Allowance figure folded straight into Inclusion Total --
    # e.g. Inclusion Total 200,534.19 = Basic Pay 128,828.90 + Other
    # Allowance 57,917.55 (the Special Allowance figure, prorated the same
    # way) + LTA 5,367.87 + Leave encashment 8,419.87. `special_allowance_fallback`
    # below reproduces exactly that: only a fallback for a genuinely-blank
    # Monthly-side 'Other Allowance', so an org whose Monthly file already
    # populates it is completely unaffected.
    # Resolved case-insensitively (unlike `headers` above, which is a strict
    # string match): these two are Master-only columns, and the real Master
    # parquet stores every one of its own columns lowercased ('fixed special
    # allowance', not 'Fixed Special Allowance') -- confirmed against the
    # live merged DataFrame, where a naive `'Fixed Special Allowance' in
    # headers` check silently never matched, so this proration never fired
    # at all despite looking correct in isolation. `prorated`/
    # `inclusion_cols`/`exclusion_cols` above don't need this: those columns
    # come from the MONTHLY file's own Title-Case headers, which this
    # function's exact-match `headers` dict already matches correctly.
    special_allowance_cols = [
        actual_column
        for wanted in ('Fixed Special Allowance', 'Fixed Other Allowance')
        for actual_column in wage_sheet.columns
        if normalize_header_name(actual_column) == normalize_header_name(wanted)
    ]

    # Master-side fixed EPF reference (e.g. 'EPF 12%', stored lowercased as
    # 'epf 12%' after the Master merge -- same case-duplicate situation as
    # special_allowance_cols above). Falls back for the Monthly-side
    # 'Employee EPF 12%' deduction cell when that cell is genuinely blank/0
    # for one specific employee while every other LOP employee's row has it
    # populated -- verified live: 5 of 6 LOP employees' Monthly upload had
    # 'Employee EPF 12%' = 1800 (Deduction Total = 2008), but one employee's
    # row had it blank (Deduction Total = 208), silently dropping their PF
    # out of Deduction Total/Take Home even though the Master file's own
    # 'EPF 12%' for that same employee was 1800 like everyone else.
    epf_master_cols = [
        actual_column
        for wanted in ('EPF 12%',)
        for actual_column in wage_sheet.columns
        if normalize_header_name(actual_column) == normalize_header_name(wanted)
    ]

    writable_columns = prorated + inclusion_cols + exclusion_cols + [
        'Inclusion Total', 'Exclusion Total', 'Gross Salary', 'Gross',
        'Deduction Total', 'Take Home', 'LOP Days', 'Month Days', 'LOP Pay',
        'Employee EPF 12%',
    ] + special_allowance_cols + epf_master_cols
    for column in writable_columns:
        if column in headers:
            primary_column = headers[column]
            wage_sheet[primary_column] = wage_sheet[primary_column].astype(object)
            # write_with_siblings()/read_with_siblings() below also touch any
            # same-field duplicate column (e.g. a lowercase 'basic pay' left
            # over from the Master merge, alongside 'Basic Pay') -- those need
            # the same object-dtype cast, or assigning a prorated float into
            # a sibling pandas still has typed as int64/Int64 raises
            # "Invalid value '...' for dtype 'Int64'" and the whole request
            # 500s. Verified live: a real Monthly+Master merge produced
            # exactly that crash on this employee's very first LOP row.
            for sibling in sibling_columns(column, primary_column):
                wage_sheet[sibling] = wage_sheet[sibling].astype(object)

    wage_columns = list(wage_sheet.columns)
    deduction_start = headers.get('Employee EPF 12%')
    deduction_end = headers.get('Deduction Total')
    # A wage sheet genuinely missing this deductions block (e.g. an upload
    # that only carries the salary-component columns, with no Employee EPF
    # 12%/Deduction Total section at all) used to hard-fail the ENTIRE
    # Monthly upload here, aborting LOP proration for every employee/column
    # -- including Basic Pay/HRA/Inclusion Total/Exclusion Total/Gross,
    # none of which depend on this block at all. Skip only the
    # Deduction Total/Take Home computation below (which genuinely can't be
    # done without knowing where that column range starts and ends) and
    # still prorate everything else, so a template without a deductions
    # section no longer blocks LOP processing outright.
    has_deduction_block = deduction_start is not None and deduction_end is not None
    if not has_deduction_block:
        print(
            "WARNING: Wage Sheet has no 'Employee EPF 12%'/'Deduction Total' columns -- "
            "skipping Deduction Total/Take Home proration; all other LOP-adjusted "
            "columns (Basic Pay, HRA, Inclusion/Exclusion Total, Gross, etc.) are still processed.",
            file=sys.stderr,
        )

    employees_processed = 0
    rows_updated = 0
    for _, attendance_row in attendance.iterrows():
        code = normalize_id(attendance_row['Code'])
        lop = float(attendance_row['LOP Days'])
        month_days = float(attendance_row['Month Days'])
        if month_days <= 0:
            continue

        matching_rows = wage_sheet.index[wage_sheet[code_column].astype(str).apply(normalize_id).str.strip() == code]
        if len(matching_rows) == 0:
            continue
        for row_index in matching_rows:
            total_lop_deduction = 0.0
            for column in prorated:
                if column in headers:
                    if column == 'Dearness Allowance':
                        # Exact Monthly-side cell only -- no same-field
                        # duplicate/sibling fallback. A blank/0 Dearness
                        # Allowance here is a deliberate input (this org's
                        # source data legitimately leaves DA empty for these
                        # employees), and read_with_siblings()'s duplicate-
                        # column rescue -- built for a genuinely different
                        # case, where the correctly-cased primary was
                        # accidentally 0 from a merge artifact while a
                        # differently-cased duplicate held the real figure --
                        # was instead reviving a stale/Master-sourced
                        # nonzero "dearness allowance" duplicate over an
                        # intentional 0, so the Wage Sheet kept showing an
                        # old DA value the Page 7 LOP output never had.
                        old = number_value(wage_sheet.at[row_index, headers[column]])
                    else:
                        old = read_with_siblings(row_index, column)
                    new = round(old * ((month_days - lop) / month_days), 2)
                    total_lop_deduction += (old - new)
                    write_with_siblings(row_index, column, new)

            special_allowance_fallback = 0.0
            for special_allowance_col in special_allowance_cols:
                if special_allowance_col in headers:
                    old_sa = read_with_siblings(row_index, special_allowance_col)
                    new_sa = round(old_sa * ((month_days - lop) / month_days), 2)
                    write_with_siblings(row_index, special_allowance_col, new_sa)
                    if special_allowance_fallback == 0.0:
                        special_allowance_fallback = new_sa

            # 'Employee EPF 12%' genuinely blank/0 on the Monthly side for this
            # one employee (verified: every other LOP employee's Monthly row
            # already has it filled in, so this only fires for the row(s)
            # actually missing it) -- fall back to the Master's own fixed
            # 'EPF 12%' reference value, which is a flat statutory amount and
            # not itself LOP-prorated (confirmed: it's identical across LOP
            # employees regardless of how many LOP days each has). This keeps
            # Deduction Total/Take Home from silently dropping PF for that
            # employee alone.
            if 'Employee EPF 12%' in headers:
                primary_epf = read_primary_only(row_index, 'Employee EPF 12%')
                if primary_epf == 0.0:
                    # Look for the real figure on a same-field duplicate
                    # first (e.g. a lowercase 'employee epf 12%' surviving
                    # the Master merge), then fall back to the Master's own
                    # separate fixed 'EPF 12%' reference. Either way, WRITE
                    # it back via write_with_siblings -- read_with_siblings()
                    # alone only returns a value, it never syncs the primary
                    # column, so the deduction-range summation below (which
                    # reads columns positionally, i.e. only the primary
                    # 'Employee EPF 12%' cell) kept seeing 0 even when a
                    # sibling correctly resolved to a nonzero figure.
                    resolved_epf = read_with_siblings(row_index, 'Employee EPF 12%')
                    if resolved_epf == 0.0:
                        for epf_master_col in epf_master_cols:
                            master_epf = read_with_siblings(row_index, epf_master_col)
                            if master_epf > 0.0:
                                resolved_epf = master_epf
                                break
                    if resolved_epf > 0.0:
                        write_with_siblings(row_index, 'Employee EPF 12%', resolved_epf)

            # number_value() (not a bare `float(x or 0)`) -- a blank/unset
            # or unresolved-formula cell comes through as float NaN, which
            # is truthy in Python, so `nan or 0` evaluates to `nan` itself
            # instead of falling through to 0. That silently poisoned
            # `inclusion`/`exclusion` (and therefore `gross`/`takehome`
            # below) to NaN for any employee with even one blank column
            # among inclusion_cols/exclusion_cols (e.g. an org's template
            # that leaves "Value Of House Accomodation" unused).
            inclusion = 0.0
            for column in inclusion_cols:
                if column in headers:
                    component_value = read_primary_only(row_index, column)
                    # 'Other Allowance' genuinely blank/zero on the Monthly
                    # side -- fall back to the already-prorated Special
                    # Allowance figure (see special_allowance_fallback /
                    # the comment above special_allowance_cols) so Inclusion
                    # Total matches Page 7's own math instead of silently
                    # dropping this employee's Special Allowance from it.
                    if column == 'Other Allowance' and component_value == 0.0:
                        component_value = special_allowance_fallback
                    inclusion += component_value

            exclusion = 0.0
            for column in exclusion_cols:
                if column in headers:
                    exclusion += read_primary_only(row_index, column)

            gross = round(inclusion + exclusion, 2)
            if 'Inclusion Total' in headers:
                write_with_siblings(row_index, 'Inclusion Total', round(inclusion, 2))
            if 'Exclusion Total' in headers:
                write_with_siblings(row_index, 'Exclusion Total', round(exclusion, 2))
            if 'Gross Salary' in headers:
                write_with_siblings(row_index, 'Gross Salary', gross)
            elif 'Gross' in headers:
                write_with_siblings(row_index, 'Gross', gross)

            # Deduction Total/Take Home need the actual column range between
            # 'Employee EPF 12%' and 'Deduction Total' (see has_deduction_block
            # above) -- skip only this part when that range doesn't exist on
            # this wage sheet; everything above (Inclusion/Exclusion Total,
            # Gross) is still fully computed and written either way.
            if has_deduction_block:
                deduction = 0.0
                start_index = wage_columns.index(deduction_start)
                end_index = wage_columns.index(deduction_end)
                for column_index in range(start_index, end_index):
                    deduction += number_value(wage_sheet.iat[row_index, column_index])

                takehome = round(gross - deduction, 2)
                wage_sheet.at[row_index, headers['Deduction Total']] = round(deduction, 2)
                if 'Take Home' in headers:
                    write_with_siblings(row_index, 'Take Home', takehome)
            # 'LOP Days' (and 'Month Days') used to be written only `if ... in headers`,
            # i.e. only when the wage sheet template already defined that column --
            # unlike 'LOP Pay' just below, which self-creates when missing. Most
            # monthly wage-sheet templates never define a raw 'LOP Days' column (LOP
            # Days lives on the Attendance file, not the output sheet), so that guard
            # silently skipped the write every time: 'LOP Days' never made it into the
            # wage sheet, so it never survived into the final payroll DataFrame either
            # -- module_6_pfmode.py's DB sync (`_numeric_col("LOP Days")`) then found no
            # such column and fell back to an all-0.0 Series, so every employee's
            # lop_days in employee_payroll_records was 0 even when lop_amount (LOP Pay)
            # was correctly nonzero. Self-create both the same way 'LOP Pay' already
            # does, so the actual LOP Days value survives end-to-end.
            if 'LOP Days' not in headers:
                wage_sheet['LOP Days'] = 0.0
                headers['LOP Days'] = 'LOP Days'
                wage_sheet['LOP Days'] = wage_sheet['LOP Days'].astype(object)
            wage_sheet.at[row_index, headers['LOP Days']] = lop
            if 'Month Days' not in headers:
                wage_sheet['Month Days'] = 0.0
                headers['Month Days'] = 'Month Days'
                wage_sheet['Month Days'] = wage_sheet['Month Days'].astype(object)
            wage_sheet.at[row_index, headers['Month Days']] = month_days
            if 'LOP Pay' not in headers:
                wage_sheet['LOP Pay'] = 0.0
                headers['LOP Pay'] = 'LOP Pay'
                wage_sheet['LOP Pay'] = wage_sheet['LOP Pay'].astype(object)
            wage_sheet.at[row_index, headers['LOP Pay']] = round(total_lop_deduction, 2)
            employees_processed += 1
            rows_updated += 1

    return wage_sheet, employees_processed, rows_updated


if __name__ == "__main__":
    root = Tk()
    root.withdraw()

    attendance_file = filedialog.askopenfilename(title="Select Attendance Excel", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not attendance_file:
        raise SystemExit

    if not has_lop_days_column_in_sheet8(attendance_file):
        messagebox.showinfo("Skipped", "Sheet 8 does not contain a 'LOP Days' column. LOP processing was skipped.")
        raise SystemExit(0)

    monthly_file = filedialog.askopenfilename(title="Select Monthly Excel", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not monthly_file:
        raise SystemExit

    ext = os.path.splitext(attendance_file)[1].lower()
    try:
        workbook = load_workbook(attendance_file, read_only=True, data_only=True)
        sheet_names = workbook.sheetnames
        sheet_title = sheet_names[7] if len(sheet_names) > 7 else sheet_names[0]
        workbook.close()
    except Exception:
        sheet_title = 0

    try:
        attendance = pd.read_excel(attendance_file, sheet_name=sheet_title, header=5)
    except Exception:
        attendance = pd.read_excel(attendance_file, sheet_name=sheet_title, header=None)

    attendance.columns = [str(i).strip() for i in attendance.columns]

    attendance = attendance[[c for c in ['Code', 'LOP Days', 'Month Days'] if c in attendance.columns]].copy()
    if 'Code' in attendance.columns:
        attendance['Code'] = attendance['Code'].astype(str).str.strip()
    if 'LOP Days' in attendance.columns:
        attendance['LOP Days'] = pd.to_numeric(attendance['LOP Days'], errors='coerce').fillna(0)
    if 'Month Days' in attendance.columns:
        attendance['Month Days'] = pd.to_numeric(attendance['Month Days'], errors='coerce').fillna(0)
    attendance = attendance[attendance['LOP Days'] > 0] if 'LOP Days' in attendance.columns else attendance.iloc[0:0]

    wb = load_workbook(monthly_file, data_only=False)
    sheet_name = find_sheet_with_required_headers(wb, ['Code', 'Inclusion Total', 'Take Home', 'Deduction Total'])
    ws = wb[sheet_name]
    ws_values = load_workbook(monthly_file, data_only=True)[sheet_name]

    header_row = find_header_row(ws, ['Code', 'Inclusion Total', 'Take Home', 'Deduction Total'])
    headers = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is not None:
            headers[str(v).strip()] = c

    missing_columns = validate_required_columns(headers.keys())
    if missing_columns:
        messagebox.showerror("Missing Columns", f"Missing required columns: {', '.join(missing_columns)}")
        raise SystemExit(0)

    default_pf_rate = detect_pf_rate_from_headers(headers.keys())
    pf_rate, pf_mode = prompt_configuration(default_pf_rate, 2)
    if pf_rate is None or pf_mode is None:
        raise SystemExit(0)

    code_header = resolve_header(headers, ['Code', 'Employee Code', 'Emp Code', 'Employee ID', 'Emp ID'])
    employee_name_header = resolve_header(headers, ['Employee Name', 'Name', 'Emp Name'])
    branch_header = resolve_header(headers, ['Branch'])
    department_header = resolve_header(headers, ['Department'])
    designation_header = resolve_header(headers, ['Designation'])
    location_header = resolve_header(headers, ['Location'])
    basic_header = resolve_header(headers, ['Basic Pay', 'Basic Salary', 'Basic'])
    pf_header = resolve_header(headers, ['Employee EPF 12%', 'Employee PF 12%', 'Employee PF 10%', 'Employee EPF 10%', 'PF Amount', 'PF'])
    deduction_total_header = resolve_header(headers, ['Deduction Total', 'Total Deduction'])
    inclusion_total_header = resolve_header(headers, ['Inclusion Total', 'Total Inclusion'])
    exclusion_total_header = resolve_header(headers, ['Exclusion Total', 'Total Exclusion'])
    gross_header = resolve_header(headers, ['Gross Salary', 'Gross', 'Net Gross'])
    take_home_header = resolve_header(headers, ['Take Home', 'Net Salary', 'Net Pay'])

    prorated = [
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)',
        'Special Allowance',
        'Bonus',
    ]

    inclusion_cols = [
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance',
        'Special Allowance',
        'Bonus',
    ]

    exclusion_cols = [
        'Statutory Bonus',
        'Value Of House Accomodation',
        'Any Contribution Paid By The Employer To Any Pension Or Provident Fund 12%',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)',
        'Any Remuneration Paid Towards Award/ Settlement',
        'Any Overtime Allowance',
        'Any Commission',
        'Any Gratuity Payable On The Termination Of Employment',
        'Any Retrenchment Compensation / Retirement Benefit Payable To The Employee Or Any Ex Gratia Payment',
        'Special Allowance',
    ]

    lop_rows = []

    for _, att in attendance.iterrows():
        code = str(att['Code']).strip() if 'Code' in attendance.columns else ""
        lop = float(att['LOP Days']) if 'LOP Days' in attendance.columns else 0.0
        md = float(att['Month Days']) if 'Month Days' in attendance.columns else 0.0
        if md <= 0:
            continue

        for r in range(header_row + 1, ws.max_row + 1):
            cell_value = ws.cell(r, headers[code_header]).value if code_header and code_header in headers else None
            if str(cell_value).strip() == code:
                record = {"Code": code, "LOP Days": lop, "Month Days": md}
                if employee_name_header:
                    record["Employee Name"] = ws.cell(r, headers[employee_name_header]).value or ""
                if branch_header:
                    record["Branch"] = ws.cell(r, headers[branch_header]).value or ""
                if department_header:
                    record["Department"] = ws.cell(r, headers[department_header]).value or ""
                if designation_header:
                    record["Designation"] = ws.cell(r, headers[designation_header]).value or ""
                if location_header:
                    record["Location"] = ws.cell(r, headers[location_header]).value or ""

                for col in prorated:
                    if col in headers:
                        cell = ws.cell(r, headers[col])
                        old_value = number_value(read_cell_value(ws, r, headers[col], ws_values))
                        new_value = round(old_value * ((md - lop) / md), 2)
                        set_cell_value_preserving_format(cell, new_value)
                        record[col] = new_value

                inclusion = 0.0
                for col in inclusion_cols:
                    if col in headers:
                        cell_value = read_cell_value(ws, r, headers[col], ws_values)
                        inclusion += number_value(cell_value)

                exclusion = 0.0
                for col in exclusion_cols:
                    if col in headers:
                        cell_value = read_cell_value(ws, r, headers[col], ws_values)
                        exclusion += number_value(cell_value)

                
                gross = round(inclusion + exclusion, 2)
                deduction = 0.0
                if deduction_total_header and deduction_total_header in headers:
                    deduction_start = headers[pf_header] if pf_header in headers else None
                    deduction_end = headers[deduction_total_header]
                    if deduction_start is not None:
                        for c in range(deduction_start, deduction_end):
                            value = read_cell_value(ws, r, c + 1, ws_values)
                            deduction += number_value(value)
                
                takehome = round(gross - deduction, 2)

                if inclusion_total_header and inclusion_total_header in headers:
                    set_cell_value_preserving_format(ws.cell(r, headers[inclusion_total_header]), round(inclusion, 2))

                if exclusion_total_header and exclusion_total_header in headers:
                    set_cell_value_preserving_format(ws.cell(r, headers[exclusion_total_header]), round(exclusion, 2))

                if gross_header and gross_header in headers:
                    set_cell_value_preserving_format(ws.cell(r, headers[gross_header]), gross)
                if deduction_total_header and deduction_total_header in headers:
                    set_cell_value_preserving_format(ws.cell(r, headers[deduction_total_header]), round(deduction, 2))
                if take_home_header and take_home_header in headers:
                    set_cell_value_preserving_format(ws.cell(r, headers[take_home_header]), takehome)

                record['Inclusion Total'] = round(inclusion, 2)
                record['Exclusion Total'] = round(exclusion, 2)
                record['Gross'] = gross
                record['Deduction Total'] = round(deduction, 2)
                record['Take Home'] = takehome
                lop_rows.append(record)

    updated_path = monthly_file
    wb.save(updated_path)

    columns = [
        'Code',
        'Employee Name',
        'Branch',
        'Department',
        'Designation',
        'Location',
        'LOP Days',
        'Month Days',
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)',
        'Special Allowance',
        'Bonus',
        'Inclusion Total',
        'Exclusion Total',
        'Gross',
        'Deduction Total',
        'Take Home',
    ]

    report_df = pd.DataFrame(lop_rows)
    for col in columns:
        if col not in report_df.columns:
            report_df[col] = ''
    report_df = report_df[columns]
    report_path = os.path.splitext(monthly_file)[0] + '_LOP Employees.xlsx'
    report_df.to_excel(report_path, index=False)

    messagebox.showinfo('Completed', 'LOP processing completed and the monthly file was updated successfully.')


def run_manual_lop_excel_tool():
    """Standalone, simplified manual LOP tool (Tk file-picker based).

    This is an ADDITION only -- a separate entry point alongside the
    existing apply_provided_lop_logic() (used by the web app) and the
    existing `if __name__ == "__main__":` wizard above. Nothing above this
    function was changed to add it, and it does not call, import from, or
    modify apply_provided_lop_logic() or any other file's processing --
    it opens its own file dialogs, reads/writes its own Excel files, and
    is only ever run when something explicitly calls this function (see
    run_manual_lop_tool.py for a standalone launcher). Every name below is
    local to this function, including `number_value`, which intentionally
    shadows nothing at module level -- the module's own top-level
    number_value() (used by apply_provided_lop_logic) is untouched.
    """
    root = Tk()
    root.withdraw()

    attendance_file = filedialog.askopenfilename(title="Select Attendance Excel", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not attendance_file:
        raise SystemExit

    monthly_file = filedialog.askopenfilename(title="Select Monthly Excel", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not monthly_file:
        raise SystemExit

    attendance = pd.read_excel(attendance_file, header=5)
    attendance.columns = [str(i).strip() for i in attendance.columns]
    attendance = attendance[['Code', 'LOP Days', 'Month Days']].copy()
    attendance['Code'] = attendance['Code'].astype(str).str.strip()
    attendance['LOP Days'] = pd.to_numeric(attendance['LOP Days'], errors='coerce').fillna(0)
    attendance['Month Days'] = pd.to_numeric(attendance['Month Days'], errors='coerce').fillna(0)
    attendance = attendance[attendance['LOP Days'] > 0]

    wb = load_workbook(monthly_file)
    ws = wb.active

    wb_values = load_workbook(monthly_file, data_only=True)
    ws_values = wb_values.active

    def number_value(value):
        if value is None:
            return 0
        if isinstance(value, str):
            value = value.strip()
            if value.startswith('=') or value == '':
                return 0
            value = value.replace(',', '')
        return float(value or 0)

    headers = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v is not None:
            headers[str(v).strip()] = c

    code_col = headers['Code']

    prorated = [
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)'
    ]

    inclusion_cols = [
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance'
    ]

    display_cols = [
        'Code',
        'Employee Name',
        'Branch',
        'Department',
        'Designation',
        'Location'
    ]

    exclusion_cols = [
        'Statutory Bonus',
        'Value Of House Accomodation',
        'Any Contribution Paid By The Employer To Any Pension Or Provident Fund 12%',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)',
        'Any Remuneration Paid Towards Award/ Settlement',
        'Any Overtime Allowance',
        'Any Commission',
        'Any Gratuity Payable On The Termination Of Employment',
        'Any Retrenchment Compensation / Retirement Benefit Payable To The Employee Or Any Ex Gratia Payment'
    ]

    deduction_start = headers['Employee EPF 12%']
    deduction_end = headers['Deduction Total']

    lop_rows = []

    for _, att in attendance.iterrows():
        code = att['Code']
        lop = float(att['LOP Days'])
        md = float(att['Month Days'])
        if md <= 0:
            continue
        for r in range(2, ws.max_row + 1):
            if str(ws.cell(r, code_col).value).strip() == code:
                record = {}
                record['Code'] = code
                record['Employee Name'] = ws.cell(r, headers['Employee Name']).value if 'Employee Name' in headers else ''
                record['Branch'] = ws.cell(r, headers['Branch']).value if 'Branch' in headers else ''
                record['Department'] = ws.cell(r, headers['Department']).value if 'Department' in headers else ''
                record['Designation'] = ws.cell(r, headers['Designation']).value if 'Designation' in headers else ''
                record['Location'] = ws.cell(r, headers['Location']).value if 'Location' in headers else ''
                record['LOP Days'] = lop
                record['Month Days'] = md

                for col in prorated:
                    if col in headers:
                        cell = ws.cell(r, headers[col])
                        value = cell.value
                        if isinstance(value, str):
                            value = ws_values.cell(r, headers[col]).value
                        old = number_value(value)
                        new = round(old * ((md - lop) / md), 2)
                        cell.value = new
                        record[col] = new

                inclusion = 0
                for col in inclusion_cols:
                    if col in headers:
                        cell_value = ws.cell(r, headers[col]).value
                        if isinstance(cell_value, str):
                            cell_value = ws_values.cell(r, headers[col]).value
                        inclusion += float(cell_value or 0)

                exclusion = 0
                for col in exclusion_cols:
                    if col in headers:
                        cell_value = ws.cell(r, headers[col]).value
                        if isinstance(cell_value, str):
                            cell_value = ws_values.cell(r, headers[col]).value
                        exclusion += float(cell_value or 0)

                gross = round(inclusion + exclusion, 2)

                deduction = 0
                for c in range(deduction_start, deduction_end):
                    value = ws.cell(r, c).value
                    if isinstance(value, str):
                        value = ws_values.cell(r, c).value
                    deduction += number_value(value)

                takehome = round(gross - deduction, 2)

                if 'Inclusion Total' in headers:
                    ws.cell(r, headers['Inclusion Total']).value = round(inclusion, 2)

                if 'Exclusion Total' in headers:
                    ws.cell(r, headers['Exclusion Total']).value = round(exclusion, 2)

                if 'Gross Salary' in headers:
                    ws.cell(r, headers['Gross Salary']).value = gross
                elif 'Gross' in headers:
                    ws.cell(r, headers['Gross']).value = gross

                ws.cell(r, headers['Deduction Total']).value = round(deduction, 2)

                if 'Take Home' in headers:
                    ws.cell(r, headers['Take Home']).value = takehome

                record['Inclusion Total'] = round(inclusion, 2)
                record['Exclusion Total'] = round(exclusion, 2)
                record['Gross'] = gross
                record['Deduction Total'] = round(deduction, 2)
                record['Take Home'] = takehome
                lop_rows.append(record)
                break

    updated_path = monthly_file.replace(".xlsx", "_Updated Monthly.xlsx")
    wb.save(updated_path)

    columns = [
        'Code',
        'Employee Name',
        'Branch',
        'Department',
        'Designation',
        'Location',
        'LOP Days',
        'Month Days',
        'Basic Pay',
        'Dearness Allowance',
        'Other Allowance',
        'LTA',
        'Leave encashment',
        'Daily Allowance',
        'Conveyance Allowance',
        'Sum Paid To Defray Special Expenses',
        'House Rent Allowance (HRA)',
        'Inclusion Total',
        'Exclusion Total',
        'Gross',
        'Deduction Total',
        'Take Home'
    ]

    df = pd.DataFrame(lop_rows)

    for c in columns:
        if c not in df.columns:
            df[c] = ''

    df = df[columns]

    df.to_excel(updated_path.replace("_Updated Monthly.xlsx", "_LOP Employees.xlsx"), index=False)

    messagebox.showinfo("Completed", "LOP Process Completed Successfully.")