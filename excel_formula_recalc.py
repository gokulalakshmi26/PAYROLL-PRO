"""
excel_formula_recalc.py

Shared Excel-formula recalculation for this app's Python-only payroll
pipeline.

openpyxl never executes Excel formulas -- data_only=True only returns
whatever a human's Excel session cached the *last* time it opened and
saved the file. Once any feature in this app (Promotion, Increment, ...)
updates an underlying input cell (e.g. Fixed Gross) while correctly
preserving a downstream formula cell untouched (as it must -- see
promotion_4.py/increment_4.py), everything derived from that formula
would otherwise keep showing whatever Excel cached BEFORE that update,
forever, since nothing else in this pipeline ever recalculates it.

This module provides a small, dependency-aware formula evaluator (SUM,
IF, ROUND, CEILING, AND, OR, cell references, ranges, percent literals)
and one entry point, recalculate_formula_columns(), that re-evaluates a
known list of formula-derived Wage Sheet columns from their live formula
text every time a Monthly workbook is parsed into a DataFrame -- not just
when the stale cached value happens to look like 0 or blank, which can't
tell "correctly zero" apart from "stale nonzero".

This org's real Monthly template derives Basic Pay/HRA/Conveyance
Allowance/Fixed Other Allowance/Inclusion Total/Exclusion Total from
Fixed Gross this way (e.g. Basic Pay = ROUND(Fixed Gross*51%), HRA =
ROUND(Basic Pay*50%), Exclusion Total = SUM(...HRA, Conveyance...)).

Used by both lop_processing_with_validation.py's read_attendance_dataframe
(the function Modules/module_4_monthlques.py's main /api/upload-monthly
flow actually parses the Monthly workbook with) and
Modules/module_8_runpayroll.py's own read_attendance_dataframe (used by
its fallback rebuild path) -- kept in one place, instead of being
duplicated independently in each, so the copies cannot silently drift out
of sync with each other the way this bug itself happened (a third,
separate "load Excel into a DataFrame" implementation existed in each of
three files, only one of which -- Modules/module_4_monthlques.py's
load_data() -- had ever been taught to recalculate formulas at all).
"""

import math
import re

import pandas as pd

from openpyxl.utils.cell import column_index_from_string


def _excel_ref_to_indices(cell_ref):
    match = re.match(r'^([A-Za-z]{1,3})([0-9]+)$', str(cell_ref).strip())
    if not match:
        return None, None
    col_letters, row_str = match.groups()
    return column_index_from_string(col_letters.upper()), int(row_str)


def _safe_numeric(value):
    try:
        if value is None:
            return 0.0
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _excel_range_values(range_ref, sheet_values, sheet_formulas, cache):
    if isinstance(range_ref, str):
        parts = range_ref.split(':')
    else:
        parts = range_ref
    if len(parts) != 2:
        return []
    start_col, start_row = _excel_ref_to_indices(parts[0])
    end_col, end_row = _excel_ref_to_indices(parts[1])
    if start_col is None or end_col is None or start_row is None or end_row is None:
        return []

    values = []
    for row in range(min(start_row, end_row), max(start_row, end_row) + 1):
        for col in range(min(start_col, end_col), max(start_col, end_col) + 1):
            value = _evaluate_excel_formula_cell(sheet_values, sheet_formulas, row, col, cache)
            values.append(_safe_numeric(value))
    return values


def _evaluate_excel_formula_cell(sheet_values, sheet_formulas, row, col, cache):
    """Resolve one cell's value for use as an INPUT to another formula:
    prefers the cell's own cached/plain value when present (correct and
    cheap for a non-formula cell, or for a formula cell already refreshed
    into `cache` by an earlier, dependency-ordered call from
    recalculate_formula_columns() below), and only falls back to
    evaluating its own formula text if nothing else is known about it
    yet."""
    if row is None or col is None:
        return 0.0
    formula_cell = sheet_formulas.cell(row=row, column=col)
    ref = None
    if formula_cell is not None and hasattr(formula_cell, 'column_letter'):
        ref = f'{formula_cell.column_letter}{row}'
    if ref and ref in cache:
        return cache[ref]

    value = sheet_values.cell(row=row, column=col).value
    if value is not None:
        if ref:
            cache[ref] = value
        return value

    if formula_cell is None or formula_cell.data_type != 'f' or formula_cell.value is None:
        if ref:
            cache[ref] = 0.0
        return 0.0

    result = _evaluate_excel_formula_text(formula_cell.value, sheet_values, sheet_formulas, cache)
    if ref:
        cache[ref] = result
    return result


def _evaluate_excel_formula_text(formula, sheet_values, sheet_formulas, cache):
    """Evaluate Excel formula text directly, ALWAYS re-computing from the
    formula itself (unlike _evaluate_excel_formula_cell, which prefers an
    existing cached/known value) -- this is what lets
    recalculate_formula_columns() force a genuinely fresh result for its
    target columns instead of picking up a stale cache."""
    formula_text = str(formula).strip()
    if formula_text.startswith('='):
        formula_text = formula_text[1:]

    formula_text = formula_text.replace('#REF!', '0')
    formula_text = re.sub(
        r'([0-9]+(?:\.[0-9]+)?)%',
        lambda m: f'({m.group(1)}*0.01)',
        formula_text,
    )

    # Convert range references into helper function calls, via a
    # placeholder token first. The cell-ref substitution below operates on
    # raw text with no notion of quoting, so a direct substitution here
    # (e.g. N4:S4 -> range_values("N4:S4")) would have its own embedded
    # "N4"/"S4" text re-matched and corrupted by that later pass. A
    # placeholder has no digit-letter cell-ref shape, so it passes through
    # untouched; the real range_values(...) call is substituted back in
    # afterwards.
    range_placeholders = {}

    def _stash_range_ref(match):
        placeholder = f'__RANGE_REF_{len(range_placeholders)}__'
        range_placeholders[placeholder] = f'range_values("{match.group(1)}:{match.group(2)}")'
        return placeholder

    formula_text = re.sub(
        r'([A-Za-z]{1,3}[0-9]+):([A-Za-z]{1,3}[0-9]+)',
        _stash_range_ref,
        formula_text,
    )

    def _replace_cell_ref(match):
        ref = match.group(1)
        return f'get_excel_value("{ref}")'

    formula_text = re.sub(r'\b([A-Za-z]{1,3}[0-9]+)\b', _replace_cell_ref, formula_text)

    for placeholder, range_call in range_placeholders.items():
        formula_text = formula_text.replace(placeholder, range_call)

    def IF(cond, true_val, false_val):
        return true_val if cond else false_val

    def CEILING(value, significance=1):
        try:
            value = float(value)
            significance = float(significance)
            if significance == 0:
                return math.ceil(value)
            return math.ceil(value / significance) * significance
        except Exception:
            return 0.0

    def AND(*args):
        return all(bool(arg) for arg in args)

    def OR(*args):
        return any(bool(arg) for arg in args)

    def SUM(*args):
        total = 0.0
        for arg in args:
            if isinstance(arg, list):
                total += sum(arg)
            else:
                total += _safe_numeric(arg)
        return total

    def _get_excel_value(ref):
        col_row = _excel_ref_to_indices(ref)
        if col_row == (None, None):
            return 0.0
        col, row = col_row
        return _evaluate_excel_formula_cell(sheet_values, sheet_formulas, row, col, cache)

    local_vars = {
        'range_values': lambda ref: _excel_range_values(ref, sheet_values, sheet_formulas, cache),
        'get_excel_value': _get_excel_value,
        'IF': IF,
        'ROUND': round,
        'CEILING': CEILING,
        'AND': AND,
        'OR': OR,
        'SUM': SUM,
    }

    try:
        return eval(formula_text, {'__builtins__': {}}, local_vars)
    except Exception:
        return 0.0


def _live_range_values(range_ref, ws, cache):
    if isinstance(range_ref, str):
        parts = range_ref.split(':')
    else:
        parts = range_ref
    if len(parts) != 2:
        return []
    start_col, start_row = _excel_ref_to_indices(parts[0])
    end_col, end_row = _excel_ref_to_indices(parts[1])
    if start_col is None or end_col is None or start_row is None or end_row is None:
        return []

    values = []
    for row in range(min(start_row, end_row), max(start_row, end_row) + 1):
        for col in range(min(start_col, end_col), max(start_col, end_col) + 1):
            values.append(_safe_numeric(resolve_live_value(ws, row, col, cache)))
    return values


def _evaluate_live_formula_text(formula, ws, cache):
    """Same formula-text-to-Python-expression pipeline as
    _evaluate_excel_formula_text, but every nested cell/range reference
    resolves through resolve_live_value()/_live_range_values() (single
    worksheet, always-live) instead of _evaluate_excel_formula_cell/
    _excel_range_values (dual sheet, prefers an already-cached value).
    Kept as its own small, separate pipeline rather than parameterizing
    the existing one, so the already-verified dual-sheet behavior used by
    recalculate_formula_columns() cannot be affected by this."""
    formula_text = str(formula).strip()
    if formula_text.startswith('='):
        formula_text = formula_text[1:]

    formula_text = formula_text.replace('#REF!', '0')
    formula_text = re.sub(
        r'([0-9]+(?:\.[0-9]+)?)%',
        lambda m: f'({m.group(1)}*0.01)',
        formula_text,
    )

    range_placeholders = {}

    def _stash_range_ref(match):
        placeholder = f'__RANGE_REF_{len(range_placeholders)}__'
        range_placeholders[placeholder] = f'range_values("{match.group(1)}:{match.group(2)}")'
        return placeholder

    formula_text = re.sub(
        r'([A-Za-z]{1,3}[0-9]+):([A-Za-z]{1,3}[0-9]+)',
        _stash_range_ref,
        formula_text,
    )

    def _replace_cell_ref(match):
        return f'get_excel_value("{match.group(1)}")'

    formula_text = re.sub(r'\b([A-Za-z]{1,3}[0-9]+)\b', _replace_cell_ref, formula_text)

    for placeholder, range_call in range_placeholders.items():
        formula_text = formula_text.replace(placeholder, range_call)

    def IF(cond, true_val, false_val):
        return true_val if cond else false_val

    def CEILING(value, significance=1):
        try:
            value = float(value)
            significance = float(significance)
            if significance == 0:
                return math.ceil(value)
            return math.ceil(value / significance) * significance
        except Exception:
            return 0.0

    def AND(*args):
        return all(bool(arg) for arg in args)

    def OR(*args):
        return any(bool(arg) for arg in args)

    def SUM(*args):
        total = 0.0
        for arg in args:
            if isinstance(arg, list):
                total += sum(arg)
            else:
                total += _safe_numeric(arg)
        return total

    def _get_excel_value(ref):
        col_row = _excel_ref_to_indices(ref)
        if col_row == (None, None):
            return 0.0
        col, row = col_row
        return resolve_live_value(ws, row, col, cache)

    local_vars = {
        'range_values': lambda ref: _live_range_values(ref, ws, cache),
        'get_excel_value': _get_excel_value,
        'IF': IF,
        'ROUND': round,
        'CEILING': CEILING,
        'AND': AND,
        'OR': OR,
        'SUM': SUM,
    }

    try:
        return eval(formula_text, {'__builtins__': {}}, local_vars)
    except Exception:
        return 0.0


def resolve_live_value(ws, row, col, cache):
    """Resolve one cell's numeric value from a SINGLE in-memory worksheet
    that was loaded/built with data_only=False and has no separate
    data_only=True 'cached values' counterpart available -- e.g. a
    workbook another feature (Promotion, Increment, ...) just finished
    writing formula-preserving updates into, in this same process, that
    has never been round-tripped through disk. Unlike
    _evaluate_excel_formula_cell (paired with a genuine data_only=True
    sheet, so it can cheaply trust an already-known value), there is no
    cached value to trust here for a formula cell -- this ALWAYS
    evaluates it from its live formula text. A non-formula cell's plain
    value is returned as-is (coerced to a number)."""
    if row is None or col is None:
        return 0.0
    cell = ws.cell(row=row, column=col)
    ref = f'{cell.column_letter}{row}' if hasattr(cell, 'column_letter') else None
    if ref and ref in cache:
        return cache[ref]

    value = cell.value
    if isinstance(value, str) and value.strip().startswith('='):
        result = _evaluate_live_formula_text(value, ws, cache)
    else:
        result = _safe_numeric(value)

    if ref:
        cache[ref] = result
    return result


# The payroll columns this org's real Wage Sheet template derives from
# Fixed Gross via live Excel formulas. Listed in dependency order so each
# one is re-evaluated only after the columns its own formula can
# reference are already refreshed in the shared cache -- Fixed Gross
# first (Basic Pay's input), then Basic Pay (HRA's input), then HRA /
# Conveyance Allowance (Exclusion Total's inputs), etc. (In practice the
# evaluator resolves any cell reference recursively on demand regardless
# of this order -- see get_excel_value()/_evaluate_excel_formula_cell()
# below -- so this ordering only affects readability/cache-fill order,
# not correctness.)
#
# This also includes every column apply_provided_lop_logic() (in
# lop_processing_with_validation.py) reads to prorate LOP and compute
# Inclusion/Exclusion/Deduction Total/Take Home ('Other Allowance', 'LTA',
# 'Leave encashment', 'Statutory Bonus', the EPF/ESI/Professional Tax
# deduction columns, etc.) -- without them listed here too, any one of
# them left as an unrecalculated formula (NaN, since this app's own
# generated workbooks have no data_only-cached value at all) would poison
# the whole LOP-proration/Inclusion-Total sum it's added into, making LOP
# Pay -- and any percentage-based Bonus calculation that reads Inclusion
# Total -- silently come out as 0/NaN even when Attendance genuinely has
# LOP days. A column that doesn't exist, or whose cell isn't actually a
# formula, is a safe no-op (see recalculate_formula_columns()'s own
# docstring), so listing every column a template *might* use here costs
# nothing for a template that doesn't.
DEFAULT_FORMULA_TARGET_COLUMNS = [
    'Fixed Gross', 'Basic Pay', 'Dearness Allowance', 'Other Allowance',
    'LTA', 'Leave encashment', 'Daily Allowance',
    'House Rent Allowance (HRA)', 'Conveyance Allowance',
    'Fixed Other Allowance', 'Sum Paid To Defray Special Expenses',
    'Inclusion Total',
    'Statutory Bonus', 'Value Of House Accomodation',
    'Any Contribution Paid By The Employer To Any Pension Or Provident Fund 12%',
    'Any Remuneration Paid Towards Award/ Settlement', 'Any Overtime Allowance',
    'Any Commission', 'Any Gratuity Payable On The Termination Of Employment',
    'Any Retrenchment Compensation / Retirement Benefit Payable To The Employee Or Any Ex Gratia Payment',
    'Exclusion Total',
    'Employee EPF 12%', 'Employee ESI .75%', 'Professional Tax',
    'Deduction Total', 'Take Home',
]


def build_raw_header_to_sheet_col(header_row_values):
    """Map each header's exact text to its true 1-based WORKSHEET column
    index, first-occurrence-wins (matching pandas' own
    df.columns.duplicated() default, which keeps the first and drops
    later ones). Must be built from the ORIGINAL, un-deduplicated header
    row -- once a duplicate-named column (this org's real template
    repeats "Fixed Gross") is dropped from a DataFrame, every later
    column's *position* in that DataFrame no longer matches its position
    in the worksheet, so locating a formula cell by
    list(df.columns).index(name) would silently resolve to the wrong
    cell for every column after the drop."""
    mapping = {}
    for i, col_name in enumerate(header_row_values):
        key = str(col_name).strip() if col_name is not None else ''
        if key and key not in mapping:
            mapping[key] = i + 1
    return mapping


def recalculate_formula_columns(df, sheet_row_numbers, raw_header_to_sheet_col, ws_values, ws_formulas,
                                 target_columns=DEFAULT_FORMULA_TARGET_COLUMNS):
    """Re-evaluate `target_columns` in `df` from their live Excel formula
    text in `ws_formulas`, in the given (dependency) order, instead of
    trusting whatever data_only=True cached from the last time a human
    opened and saved the file.

    `raw_header_to_sheet_col` (see build_raw_header_to_sheet_col above)
    must map each column's exact header text to its true 1-based
    worksheet column index. `sheet_row_numbers[i]` must give the true
    1-based worksheet row for `df` row `i`. `ws_values` is the same sheet
    loaded with data_only=True (used to resolve non-formula reference
    cells cheaply); `ws_formulas` is the same sheet loaded with
    data_only=False (used to read formula text and detect formula
    cells).

    Mutates `df` in place and also returns it. A target column that
    doesn't exist in `df`, or a cell that isn't actually a formula, is
    left completely untouched -- this is a safe no-op for any workbook
    (e.g. a plain Attendance file) that doesn't have these columns."""
    if df is None or df.empty:
        return df
    formula_cache = {}
    for target_col_name in target_columns:
        if target_col_name not in df.columns:
            continue
        col_idx = raw_header_to_sheet_col.get(target_col_name)
        if col_idx is None:
            continue

        # A formula column that pandas read as entirely blank/NaN (the
        # normal case for a workbook this app itself generated, since
        # openpyxl never caches a "last calculated" value) can get inferred
        # as a strict pandas/pyarrow string dtype. Assigning the numeric
        # `evaluated_value` computed below into a cell of such a column
        # then raises "TypeError: Invalid value ... for dtype 'str'"
        # instead of silently coercing, the way older pandas did. Every
        # caller of this function wraps it in a bare try/except, so that
        # TypeError was being swallowed silently -- leaving the WHOLE
        # column (Basic Pay, HRA, Inclusion Total, etc.) permanently NaN,
        # which in turn made LOP proration and percentage-based Bonus
        # calculations always compute a zero deduction/amount from it.
        # Widening to plain `object` dtype up front (the same fix
        # apply_provided_lop_logic() in lop_processing_with_validation.py
        # already applies to its own writable columns, for this exact
        # reason) guarantees the assignment below always succeeds.
        if df[target_col_name].dtype != object:
            df[target_col_name] = df[target_col_name].astype(object)

        for df_idx in range(len(df)):
            if df_idx >= len(sheet_row_numbers):
                break
            sheet_row_num = sheet_row_numbers[df_idx]
            formula_cell = ws_formulas.cell(row=sheet_row_num, column=col_idx)
            if formula_cell is None or formula_cell.data_type != 'f' or not formula_cell.value:
                continue
            ref = f'{formula_cell.column_letter}{sheet_row_num}'
            evaluated_value = _evaluate_excel_formula_text(formula_cell.value, ws_values, ws_formulas, formula_cache)
            formula_cache[ref] = evaluated_value
            df.at[df.index[df_idx], target_col_name] = evaluated_value
    return df
