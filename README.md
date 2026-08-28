# Employee Separation / Full & Final Settlement Module

Built against your **PayrollPro_Fixed** app (Master file column layout, `code`/`lop_days`
attendance format, and the same `load_data`/`normalize_id` conventions used in
`module_3_master.py`, `module_6_pfmode.py`, etc.). Fully tested end-to-end — see
`sample_output/` for a real run.

## Files

| File | Purpose |
|---|---|
| `separation_engine.py` | The calculation engine. No Flask/DB dependency — drop it in your project root next to `app.py`. |
| `Modules/module_11_separation.py` | Flask route wrapper (`/api/run-separation`, `/api/download-separation/...`) matching your existing module style. |
| `run_separation_cli.py` | Stand-alone command-line runner — works with just 4 Excel files, no server needed. |
| `sample_data/` | Synthetic Master / Attendance / Monthly Payroll / Separation files (derived from your real Sample master) used to prove the math. |
| `sample_output/` | The 4 output files produced from `sample_data/` — inspect these to see exactly what you'll get. |

## Installing into PayrollPro_Fixed

1. Copy `separation_engine.py` into `PayrollPro_Fixed/` (same folder as `app.py`).
2. Copy `Modules/module_11_separation.py` into `PayrollPro_Fixed/Modules/`.
3. In `app.py`, add `"module_11_separation"` to the `modules_list` array:
   ```python
   modules_list = [
       "module_2_org", "module_3_master", "module_4_monthlques",
       "module_6_pfmode", "module_7_uploadattendance", "module_8_runpayroll",
       "module_9_download", "module_10_aduittail",
       "module_11_separation",     # <-- add this line
   ]
   ```
4. Restart the app. New endpoints:
   - `POST /api/run-separation` — multipart form fields: `separation_file` (required),
     `monthly_file` (required), `attendance_file` (required), `master_file`
     (optional — falls back to the persisted Master upload), `pf_rate` (optional,
     default `0.12`), `pf_cap` (optional), `replace_active_master` (`"true"` to make
     the trimmed master the new active one).
   - `GET /api/download-separation/<run_dir>/<filename>` — download a generated file.

## Running stand-alone (no server, no DB — just the 4 Excel files)

```bash
pip install pandas openpyxl

python run_separation_cli.py \
  --master        Master.xlsx \
  --attendance    Attendance.xlsx \
  --monthly       Monthly_Payroll.xlsx \
  --separation    Separation.xlsx \
  --output-dir    ./output \
  --pf-rate 0.12
```

Try it right now against the included sample data:

```bash
python run_separation_cli.py \
  --master sample_data/Master.xlsx \
  --attendance sample_data/Attendance.xlsx \
  --monthly sample_data/Monthly_Payroll.xlsx \
  --separation sample_data/Separation.xlsx \
  --output-dir ./output
```

## What it does (matches the master prompt exactly)

1. **Employee ID** is the join key across Master / Attendance / Monthly Payroll / Separation.
2. **Total Days** is always the true calendar length of the exit month (`calendar.monthrange`,
   leap years included) — never hardcoded.
3. **Worked Days** = `MAX(0, (ExitDay − 1) − LOP)`, clamped so it's never negative.
4. **Proration** uses the exact official formula:
   `Prorated = Monthly − (Monthly / TotalDays × (TotalDays − WorkedDays))`
   applied to Basic Pay, DA, Other Allowance, LTA, Leave Encashment, Statutory Bonus,
   Value Of House Accommodation, Conveyance Allowance, Special Expense Allowance, HRA.
5. **Never prorated**: Daily Allowance, Overtime, Commission, Award/Settlement,
   Gratuity, Retrenchment/Ex-Gratia — carried through as-is from Monthly Payroll.
6. **Employer PF** is recalculated on the *prorated* Basic Pay (optionally capped
   at a statutory wage ceiling via `--pf-cap`).
7. **Inclusion Total / Exclusion Total / Gross / Net Salary** are always recomputed
   from the updated values — never copied from source files — and internally
   validated (Gross = Inclusion + Exclusion, Net = Gross, totals = sum of parts).
8. **Settlement calculation happens before** removal from the active files (rule
   #17), so no salary data is ever lost.
9. Employees not in the Separation file are **never touched** in Master, Attendance,
   or Monthly Payroll.
10. Employees the engine can't fully match (e.g. missing from Monthly Payroll) are
    **logged in an "Issues" sheet** inside the settlement workbook instead of being
    silently dropped.
11. Outputs are styled (bold header row, currency formatting, frozen header, auto
    column widths) so they open ready to use, not as a raw data dump.

## Column name flexibility

The engine auto-detects Employee ID / Name / Date of Exit / Reason / LOP columns
under many common aliases (`code`, `employee id`, `emp code`, `lop_days`, `lop`,
etc.) and matches salary component columns against your Master file's exact
headers (`Basic Pay`, `Value Of House Accomodation`, `Sum Paid To Defray Special
Expenses`, …) as well as common alternates (`Basic Salary`, `HRA`, …), so it works
whether "Monthly Payroll Excel" is your Master-style sheet or a Wage_Sheet export
from Run Payroll.
