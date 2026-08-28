#!/usr/bin/env python3
"""
run_separation_cli.py
======================
Stand-alone entry point for the Employee Separation / Full & Final Settlement
module. Works with NO Flask app, NO database — exactly the four Excel files
described in the master prompt in, four Excel files out.

Usage
-----
    python run_separation_cli.py \
        --master        Master.xlsx \
        --attendance    Attendance.xlsx \
        --monthly       Monthly_Payroll.xlsx \
        --separation    Separation.xlsx \
        --output-dir    ./output \
        [--pf-rate 0.12] [--pf-cap 15000] [--master-sheet "Working 1"]

Exit code is 0 on success (even if some employees were skipped and logged as
issues) and non-zero if the run could not complete at all.
"""

import argparse
import sys

from separation_engine import run_employee_separation, DEFAULT_PF_RATE


def main():
    parser = argparse.ArgumentParser(
        description="Employee Separation / Full & Final Settlement automation."
    )
    parser.add_argument("--master", required=True, help="Path to the Master Excel file")
    parser.add_argument("--attendance", required=True, help="Path to the Attendance Excel file")
    parser.add_argument("--monthly", required=True, help="Path to the Monthly Payroll Excel file")
    parser.add_argument("--separation", required=True, help="Path to the Employee Separation Excel file")
    parser.add_argument("--output-dir", default="./output", help="Folder to write the four output files into")
    parser.add_argument("--master-sheet", default="Working 1", help="Sheet name inside the Master Excel")
    parser.add_argument("--pf-rate", type=float, default=DEFAULT_PF_RATE, help="Employer PF rate, e.g. 0.12 for 12%%")
    parser.add_argument("--pf-cap", type=float, default=None, help="Statutory PF wage ceiling, if applicable")
    args = parser.parse_args()

    try:
        result = run_employee_separation(
            master_path=args.master,
            attendance_path=args.attendance,
            monthly_path=args.monthly,
            separation_path=args.separation,
            output_dir=args.output_dir,
            master_sheet=args.master_sheet,
            pf_rate=args.pf_rate,
            pf_cap=args.pf_cap,
        )
    except Exception as e:
        print(f"[FAILED] {e}", file=sys.stderr)
        sys.exit(1)

    print("=" * 70)
    print("EMPLOYEE SEPARATION / FULL & FINAL SETTLEMENT — RUN COMPLETE")
    print("=" * 70)
    print(f"  Employees settled : {result.processed_count}")
    print(f"  Employees skipped : {result.skipped_count}")
    print()
    print("  Output files:")
    print(f"    - {result.settlement_path}")
    print(f"    - {result.updated_master_path}")
    print(f"    - {result.updated_attendance_path}")
    print(f"    - {result.updated_monthly_path}")

    if result.issues:
        print()
        print(f"  ⚠ {len(result.issues)} issue(s) logged (see 'Issues' sheet in the settlement file):")
        for i in result.issues:
            print(f"    - [{i.employee_id}] {i.employee_name}: {i.issue}")
    print("=" * 70)


if __name__ == "__main__":
    main()
