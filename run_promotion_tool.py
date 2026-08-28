"""Standalone launcher for the Promotion Excel tool.

Run this file directly (python run_promotion_tool.py) to open the file
pickers and apply Promotion increments to a Master + Monthly Excel pair,
using a Promotion Excel of increments. This does not touch, import from,
or affect the web app's Page 4 Promotion workflow (app.py / Modules/*) --
it only calls the new, additive run_promotion_excel_tool() function in
promotion_4.py.
"""
from promotion_4 import run_promotion_excel_tool

if __name__ == "__main__":
    run_promotion_excel_tool()
