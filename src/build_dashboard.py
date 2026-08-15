#!/usr/bin/env python3
"""
build_dashboard.py

Adds a "Dashboard" sheet to a multi-sheet workbook (like the QC report
produced by qc_checks.py), listing every other sheet name with a
hyperlink to jump straight to it — and adds a "Back to Dashboard"
hyperlink on every other sheet. Also forces every cell to text format so
IDs, ZIP codes, and phone numbers don't lose leading zeros when the
workbook is reopened. Handy when a QC run produces a dozen-plus sheets
and reviewers need to navigate between them quickly.

Example:
    python build_dashboard.py --input ./output/qc_report.xlsx
"""

import argparse
import os
import sys

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, NamedStyle


def build_dashboard(file_path):
    print("Loading workbook...")
    existing_sheets = pd.read_excel(file_path, sheet_name=None, dtype=str)
    all_sheet_names = list(existing_sheets.keys())

    if "Dashboard" in all_sheet_names:
        print("A 'Dashboard' sheet already exists; it will be regenerated.")
        all_sheet_names.remove("Dashboard")

    df_dashboard = pd.DataFrame(all_sheet_names, columns=["Sheet Names"])
    existing_sheets["Dashboard"] = df_dashboard
    ordered_sheet_names = ["Dashboard"] + all_sheet_names

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        for sheet_name in ordered_sheet_names:
            df_to_write = existing_sheets[sheet_name]
            df_to_write.to_excel(writer, sheet_name=sheet_name, index=False)

            workbook = writer.book
            worksheet = workbook[sheet_name]
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.number_format = "@"

            if sheet_name != "Dashboard":
                p1_cell = worksheet["P1"]
                p1_cell.value = "Dashboard"
                p1_cell.hyperlink = "#Dashboard!A1"
                p1_cell.style = "Hyperlink"

        dashboard_sheet = writer.book["Dashboard"]
        hyperlink_style = NamedStyle(name="Hyperlink")
        hyperlink_style.font = Font(color="0000FF", underline="single")
        if "Hyperlink" not in writer.book.named_styles:
            writer.book.add_named_style(hyperlink_style)

        for cell in dashboard_sheet["A"][1:]:
            sheet_to_link = cell.value
            if sheet_to_link in all_sheet_names:
                cell.hyperlink = f"#'{sheet_to_link}'!A1"
                cell.style = "Hyperlink"

    print(f"Dashboard sheet created with hyperlinks. All sheets formatted as text. File: {file_path}")


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Path to the .xlsx workbook to add a Dashboard sheet to")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if not os.path.exists(args.input):
        sys.exit(f"File not found: {args.input}")
    build_dashboard(args.input)
