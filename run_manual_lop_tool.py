"""Standalone launcher for the manual LOP Excel tool.

Run this file directly (python run_manual_lop_tool.py) to open the file
pickers and process LOP for one Attendance + Monthly Excel pair. This does
not touch, import from, or affect the web app's payroll pipeline
(app.py / Modules/*) or the existing apply_provided_lop_logic() used there --
it only calls the new, additive run_manual_lop_excel_tool() function in
lop_processing_with_validation.py.
"""
from lop_processing_with_validation import run_manual_lop_excel_tool

if __name__ == "__main__":
    run_manual_lop_excel_tool()
