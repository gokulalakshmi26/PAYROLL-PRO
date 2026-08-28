"""
sales_commission_4.py

Sales Commission processing for Page 4.

IMPORTANT:
- This module only processes Sales Commission.
- It does not modify attendance, LOP, bonus, increment, OT, PF,
  ESI, deductions, salary, gross, net salary, Total Exclusion, or any
  other payroll logic.
- Employee matching is done using "Code" (not Employee Name, and not
  Employee ID unless that literally *is* the Code column already used
  elsewhere in the workbook).
- It updates the "Commission Amount" column on BOTH of the application's
  existing files:
    * the Master file (a parquet-backed pandas DataFrame -- see
      Modules/module_3_master.py / module_4_monthlques.py, which already
      updates this same Master DataFrame in place for Increment)
    * the Monthly/Wage Sheet (an Excel workbook, updated in place with
      openpyxl so formatting/formulas/merged cells are preserved)
"""

import io
import sys
from copy import copy

from openpyxl import load_workbook

# Aliases accepted for the employee code column, in both the Sales
# Commission file and the Master/Monthly/Wage Sheet. These files do not
# always spell this column literally "Code" (e.g. "Employee Code",
# "Emp Code", "Employee ID"), so matching must not be limited to an exact
# literal match.
CODE_COLUMN_ALIASES = [
    "code",
    "employee code",
    "emp code",
    "employee id",
    "emp id",
    "id",
    "empid",
    "employee_id",
    "staff id",
    "staff_id",
    "employee no",
    "employee_no",
    "emp no",
    "emp_no",
    "token no",
    "token_no",
    "member id",
    "member_id",
    "staff no",
    "token",
    "emp. code",
    "emp.id",
]

# Aliases accepted for the commission amount column in the Sales
# Commission file (the source). The Master/Monthly output column name
# remains exactly "Commission Amount" and is not affected by this list.
SALES_COMMISSION_AMOUNT_ALIASES = [
    "sales commission amount",
    "commission amount",
    "sales commission",
    "commission",
    "sales commission amt",
    "commission amt",
]

COMMISSION_AMOUNT_COLUMN = "Commission Amount"


def normalize_header(value):
    """Normalize a header for safe comparison."""
    if value is None:
        return ""

    return " ".join(
        str(value).strip().lower().replace("_", " ").split()
    )


def normalize_code(value):
    """Normalize employee code for matching."""
    if value is None:
        return ""

    return str(value).strip()


def find_header_row(ws, required_header_groups=None):
    """
    Find the header row.

    required_header_groups is a list of alias groups. The row must
    contain, for each group, at least one alias from that group.
    e.g. [CODE_COLUMN_ALIASES, SALES_COMMISSION_AMOUNT_ALIASES]
    requires both a code-like column and an amount-like column to be
    present, regardless of which exact alias spelling is used.
    """

    required_header_groups = required_header_groups or []

    normalized_groups = [
        {normalize_header(alias) for alias in group}
        for group in required_header_groups
    ]

    for row in range(1, ws.max_row + 1):

        found_headers = set()

        for col in range(1, ws.max_column + 1):
            value = ws.cell(row=row, column=col).value

            if value is not None:
                found_headers.add(normalize_header(value))

        if all(found_headers & group for group in normalized_groups):
            return row

    return None


def get_headers(ws, header_row):
    """
    Return normalized header -> actual column number.
    """

    headers = {}

    for col in range(1, ws.max_column + 1):

        value = ws.cell(
            row=header_row,
            column=col
        ).value

        if value is not None:

            normalized = normalize_header(value)

            if normalized:
                headers[normalized] = col

    return headers


def find_existing_column(headers, possible_names):
    """
    Find an existing column using multiple possible names.
    """

    for name in possible_names:

        normalized = normalize_header(name)

        if normalized in headers:
            return headers[normalized]

    return None


def copy_column_style(ws, source_col, target_col):
    """
    Copy formatting from the previous column.

    This only applies when a required column needs to be created.
    """

    for row in range(1, ws.max_row + 1):

        source = ws.cell(
            row=row,
            column=source_col
        )

        target = ws.cell(
            row=row,
            column=target_col
        )

        if source.has_style:

            target.font = copy(source.font)
            target.fill = copy(source.fill)
            target.border = copy(source.border)
            target.alignment = copy(source.alignment)
            target.number_format = source.number_format
            target.protection = copy(source.protection)

    source_letter = ws.cell(
        row=1,
        column=source_col
    ).column_letter

    target_letter = ws.cell(
        row=1,
        column=target_col
    ).column_letter

    ws.column_dimensions[target_letter].width = (
        ws.column_dimensions[source_letter].width
    )


def get_or_create_commission_column(ws, header_row, headers):
    """
    Find the Wage Sheet 'Commission Amount' column.

    If it does not exist, create exactly that column.
    """

    commission_col = find_existing_column(
        headers,
        [COMMISSION_AMOUNT_COLUMN]
    )

    if commission_col is not None:
        return commission_col

    # Create ONLY the required column.
    commission_col = ws.max_column + 1

    ws.cell(
        row=header_row,
        column=commission_col
    ).value = COMMISSION_AMOUNT_COLUMN

    # Preserve the appearance of the previous column.
    if commission_col > 1:
        copy_column_style(
            ws,
            commission_col - 1,
            commission_col
        )

    return commission_col


def build_commission_map(sales_file_content):
    """
    Read the uploaded Sales Commission Excel file and build:

        commission_map[normalized Code] = Sales Commission Amount

    Codes are normalized with normalize_code() (str(code).strip()).
    """

    if not sales_file_content:
        raise ValueError(
            "Sales Commission file content is empty."
        )

    sales_wb = load_workbook(
        io.BytesIO(sales_file_content),
        data_only=True
    )

    sales_ws = sales_wb.active

    sales_header_row = find_header_row(
        sales_ws,
        [
            CODE_COLUMN_ALIASES,
            SALES_COMMISSION_AMOUNT_ALIASES
        ]
    )

    if sales_header_row is None:
        raise ValueError(
            "Sales Commission file must contain an employee code "
            "column (e.g. 'Code', 'Employee Code', 'Emp ID') and a "
            "commission amount column (e.g. 'Sales Commission Amount', "
            "'Commission Amount')."
        )

    sales_headers = get_headers(
        sales_ws,
        sales_header_row
    )

    sales_code_col = find_existing_column(
        sales_headers,
        CODE_COLUMN_ALIASES
    )

    sales_amount_col = find_existing_column(
        sales_headers,
        SALES_COMMISSION_AMOUNT_ALIASES
    )

    if sales_code_col is None:
        raise ValueError(
            "Employee code column not found in Sales Commission file."
        )

    if sales_amount_col is None:
        raise ValueError(
            "Commission amount column not found "
            "in Sales Commission file."
        )

    commission_map = {}

    for row in range(
        sales_header_row + 1,
        sales_ws.max_row + 1
    ):

        code = normalize_code(
            sales_ws.cell(
                row=row,
                column=sales_code_col
            ).value
        )

        amount = sales_ws.cell(
            row=row,
            column=sales_amount_col
        ).value

        if not code:
            continue

        # Keep the original amount. Do not alter the calculation.
        commission_map[code] = amount

    if not commission_map:
        raise ValueError(
            "No Sales Commission records were found."
        )

    print(
        f"DEBUG: Sales Commission Codes: {list(commission_map.keys())}",
        file=sys.stderr
    )

    return commission_map


def apply_commission_to_master_dataframe(
    commission_map,
    master_df,
    code_column
):
    """
    Update the existing Master DataFrame's 'Commission Amount' column.

    The live app's canonical Master is a parquet-backed pandas DataFrame
    (see Modules/module_3_master.py / module_4_monthlques.py), so unlike
    the Monthly/Wage Sheet phase this updates the DataFrame directly,
    matching the same pattern already used for Increment.

    `code_column` is the actual employee-code column name in master_df,
    already resolved by the caller (e.g. via the app's existing
    select_best_id_column()/POSSIBLE_ID_COLS) -- this module does not
    re-implement ID-column detection.

    Only rows whose Code matches commission_map are written. Every other
    existing value (including pre-existing Commission Amount data for
    employees not present in this Sales Commission file) is left
    untouched.

    Returns (updated_master_df, matched_count, commission_column_name).
    """

    if master_df is None or master_df.empty:
        raise ValueError("Master file is empty.")

    if not code_column or code_column not in master_df.columns:
        raise ValueError(
            "Employee code column not found in Master file."
        )

    updated_master_df = master_df.copy()

    commission_col = None
    for col in updated_master_df.columns:
        if normalize_header(col) == normalize_header(COMMISSION_AMOUNT_COLUMN):
            commission_col = col
            break

    if commission_col is None:
        commission_col = COMMISSION_AMOUNT_COLUMN
        updated_master_df[commission_col] = None
        print(
            f"'{COMMISSION_AMOUNT_COLUMN}' column not found in Master "
            "-- created it",
            file=sys.stderr
        )
    else:
        # Cast to plain object dtype so writing a mix of matched values
        # and untouched pre-existing values never hits a pandas
        # nullable-dtype casting error.
        updated_master_df[commission_col] = (
            updated_master_df[commission_col].astype(object)
        )
        print(
            f"'{COMMISSION_AMOUNT_COLUMN}' column found in Master "
            "-- updating it",
            file=sys.stderr
        )

    code_series = updated_master_df[code_column].apply(normalize_code)
    mapped_values = code_series.map(commission_map)

    matched_mask = mapped_values.notna()

    updated_master_df.loc[matched_mask, commission_col] = (
        mapped_values[matched_mask]
    )

    matched = int(matched_mask.sum())

    return updated_master_df, matched, commission_col


def apply_commission_to_monthly_workbook(
    commission_map,
    monthly_file_content
):
    """
    Update the existing Monthly/Wage Sheet workbook's 'Commission Amount'
    column and return the updated workbook bytes, preserving formatting,
    formulas, merged cells and every other untouched cell.

    Returns (updated_monthly_content, matched_count).
    """

    if not monthly_file_content:
        raise ValueError(
            "Monthly/Wage Sheet file content is empty."
        )

    # Loaded with data_only=True, so formula cells resolve to their
    # last-calculated numbers instead of formula text. This matters because
    # saving a workbook that was loaded with data_only=False discards the
    # cached results of every UNTOUCHED formula cell in the sheet (e.g.
    # Basic Pay/HRA/Inclusion-Exclusion Total are commonly
    # '=ROUND(...)'/'=SUM(...)' formulas), which would silently zero out
    # every employee's salary breakdown except the ones this function
    # actually writes Commission Amount into.
    monthly_wb = load_workbook(
        io.BytesIO(monthly_file_content),
        data_only=True
    )

    monthly_ws = monthly_wb.active

    monthly_header_row = find_header_row(
        monthly_ws,
        [CODE_COLUMN_ALIASES]
    )

    if monthly_header_row is None:
        raise ValueError(
            "Employee code column not found in Monthly/Wage Sheet "
            "(looked for 'Code', 'Employee Code', 'Emp ID', and "
            "similar aliases)."
        )

    monthly_headers = get_headers(
        monthly_ws,
        monthly_header_row
    )

    monthly_code_col = find_existing_column(
        monthly_headers,
        CODE_COLUMN_ALIASES
    )

    if monthly_code_col is None:
        raise ValueError(
            "Employee code column not found in Monthly/Wage Sheet."
        )

    commission_col = get_or_create_commission_column(
        monthly_ws,
        monthly_header_row,
        monthly_headers
    )

    print(
        f"DEBUG: Monthly/Wage Sheet Commission Amount column: {commission_col}",
        file=sys.stderr
    )

    updated_count = 0

    for row in range(
        monthly_header_row + 1,
        monthly_ws.max_row + 1
    ):

        monthly_code = normalize_code(
            monthly_ws.cell(
                row=row,
                column=monthly_code_col
            ).value
        )

        if not monthly_code:
            continue

        if monthly_code not in commission_map:
            # Do NOT write zero.
            # Do NOT overwrite existing unrelated values.
            continue

        commission_amount = commission_map[monthly_code]

        # Write ONLY Commission Amount.
        monthly_ws.cell(
            row=row,
            column=commission_col
        ).value = commission_amount

        updated_count += 1

    output_io = io.BytesIO()
    monthly_wb.save(output_io)
    output_io.seek(0)

    return output_io.getvalue(), updated_count


def calculate_sales_commission(
    sales_file_content,
    master_df,
    monthly_file_content,
    master_code_column
):
    """
    Process Sales Commission and update BOTH the existing Master file and
    the existing Monthly/Wage Sheet.

    Parameters
    ----------
    sales_file_content : bytes
        Uploaded Sales Commission Excel file.

    master_df : pandas.DataFrame
        The application's existing Master file, already loaded from its
        canonical parquet-backed store (see get_master_path_from_session_or_db()
        / pd.read_parquet(master_path) in Modules/module_4_monthlques.py).

    monthly_file_content : bytes
        The application's existing Monthly/Wage Sheet Excel file.

    master_code_column : str
        The actual employee-code column name in master_df, already
        resolved by the caller via the app's existing
        select_best_id_column()/POSSIBLE_ID_COLS.

    Returns
    -------
    (updated_master_df, updated_monthly_content, summary)
        updated_master_df : pandas.DataFrame -- Master with 'Commission
            Amount' populated for matching employees.
        updated_monthly_content : bytes -- Monthly/Wage Sheet workbook
            with 'Commission Amount' populated for matching employees.
        summary : dict -- {'codes_processed', 'master_matched',
            'monthly_matched', 'commission_column'}, so the caller (Page 4's
            Continue handler) can show a completion confirmation the same
            way it already does for Increment.

    Processing
    ----------
    1. Read Sales Commission Excel -> commission_map[Code] = Amount.
    2. Update Master DataFrame's 'Commission Amount' (find/create).
    3. Update Monthly/Wage Sheet workbook's 'Commission Amount' (find/create).
    4. Leave every unrelated calculation (Total Exclusion, Gross, Net
       Salary, etc.) untouched -- that is the existing payroll
       calculation's responsibility, not this module's.
    """

    commission_map = build_commission_map(sales_file_content)

    updated_master_df, master_matched, master_commission_col = (
        apply_commission_to_master_dataframe(
            commission_map,
            master_df,
            master_code_column
        )
    )

    updated_monthly_content, monthly_matched = (
        apply_commission_to_monthly_workbook(
            commission_map,
            monthly_file_content
        )
    )

    print(f"DEBUG: Master matches: {master_matched}", file=sys.stderr)
    print(f"DEBUG: Monthly matches: {monthly_matched}", file=sys.stderr)
    print(
        f"DEBUG: Master Commission Amount column: {master_commission_col}",
        file=sys.stderr
    )

    # ---------------------------------------------------------
    # SAFETY CHECK -- do not silently produce unchanged workbooks.
    # ---------------------------------------------------------

    if master_matched == 0 and monthly_matched == 0:
        raise ValueError(
            "No Sales Commission employee Code matched the Master File "
            "or Monthly/Wage Sheet.\n\n"
            f"Sales Commission Codes: {list(commission_map.keys())}"
        )

    if master_matched == 0:
        print(
            "WARNING: Sales Commission processed, but no employee Code "
            "matched the Master File (only the Monthly/Wage Sheet).",
            file=sys.stderr
        )

    if monthly_matched == 0:
        print(
            "WARNING: Sales Commission processed, but no employee Code "
            "matched the Monthly/Wage Sheet (only the Master File).",
            file=sys.stderr
        )

    summary = {
        "codes_processed": len(commission_map),
        "master_matched": master_matched,
        "monthly_matched": monthly_matched,
        "commission_column": master_commission_col,
    }

    return updated_master_df, updated_monthly_content, summary
