#!/usr/bin/env python3
"""
csv_to_xlsx.py

Converts a single CSV or legacy .xls file to .xlsx.

Example:
    python csv_to_xlsx.py --input ./sample_data/breach_export.csv
    python csv_to_xlsx.py --input ./sample_data/breach_export.csv --output ./output/converted.xlsx
"""

import argparse
import os
import sys

import pandas as pd


def convert_to_xlsx(input_file, output_file=None):
    file_ext = os.path.splitext(input_file)[1].lower()
    output_file = output_file or (os.path.splitext(input_file)[0] + ".xlsx")

    if file_ext == ".csv":
        df = pd.read_csv(input_file)
    elif file_ext == ".xls":
        df = pd.read_excel(input_file, engine="xlrd")
    else:
        sys.exit(f"Unsupported file type: {file_ext}")

    os.makedirs(os.path.dirname(output_file) or ".", exist_ok=True)
    df.to_excel(output_file, index=False, engine="openpyxl")
    print(f"Converted '{input_file}' to '{output_file}'")


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Path to source .csv or .xls file")
    parser.add_argument("--output", help="Path for the output .xlsx file (defaults to same name, .xlsx extension)")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if not os.path.exists(args.input):
        sys.exit(f"Input file not found: {args.input}")
    convert_to_xlsx(args.input, args.output)
