#!/usr/bin/env python3
"""
batch_csv_to_xlsx.py

Converts multiple CSV files to .xlsx, with automatic encoding detection
and explicit leading-zero preservation (source data like ZIP codes, SSNs,
and ID numbers commonly lose leading zeros on a naive read/write round
trip if pandas infers them as numeric).

Two ways to select files:
  - Pass --input-dir to convert every .csv file in a folder.
  - Pass --files with one or more explicit paths.
  - Run with no arguments to get a native file-picker dialog (requires a
    graphical environment; falls back to an error message on headless
    machines/servers).

Example:
    python batch_csv_to_xlsx.py --input-dir ./sample_data/raw_csvs
    python batch_csv_to_xlsx.py --files a.csv b.csv c.csv
"""

import argparse
import os
import sys

import chardet
import openpyxl
import pandas as pd
from openpyxl.styles import numbers


def detect_encoding(file_path):
    with open(file_path, "rb") as f:
        raw_data = f.read(min(1024 * 1024, os.path.getsize(file_path)))
    result = chardet.detect(raw_data)
    print(f"Detected encoding for {os.path.basename(file_path)}: "
          f"{result['encoding']} (confidence {result['confidence']:.2f})")
    return result["encoding"]


def convert_csv_to_xlsx(csv_file, output_dir=None):
    file_name = os.path.basename(csv_file)
    file_base = os.path.splitext(file_name)[0]
    out_dir = output_dir or os.path.dirname(csv_file)
    output_file = os.path.join(out_dir, file_base + ".xlsx")
    sheet_name = file_base[:31]  # Excel sheet name length limit

    print(f"Converting {file_name}...")

    encoding = detect_encoding(csv_file) or "latin-1"
    try:
        df = pd.read_csv(csv_file, encoding=encoding, dtype=str)
    except UnicodeDecodeError:
        print("Detected encoding failed. Retrying with latin-1...")
        df = pd.read_csv(csv_file, encoding="latin-1", dtype=str)
    except Exception:
        print("Read error. Retrying with latin-1 and skipping bad lines...")
        df = pd.read_csv(csv_file, encoding="latin-1", on_bad_lines="skip", dtype=str)

    os.makedirs(out_dir, exist_ok=True)
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        worksheet = writer.sheets[sheet_name]
        for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row, min_col=1, max_col=worksheet.max_column):
            for cell in row:
                cell.number_format = numbers.FORMAT_TEXT

    # Second pass: force any cell openpyxl still inferred as numeric back to its
    # original string form, guaranteeing leading zeros survive.
    wb = openpyxl.load_workbook(output_file)
    ws = wb[sheet_name]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.number_format = numbers.FORMAT_TEXT
            if isinstance(cell.value, (int, float)):
                original_value = df.iloc[cell.row - 2, cell.column - 1] if cell.row > 1 else None
                if original_value is not None:
                    cell.value = str(original_value)
    wb.save(output_file)

    print(f"Successfully converted to: {output_file}")
    return output_file


def select_csv_files_gui():
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    return filedialog.askopenfilenames(title="Select CSV file(s) to convert", filetypes=[("CSV files", "*.csv")])


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input-dir", help="Convert every .csv file found in this folder")
    parser.add_argument("--files", nargs="+", help="Explicit list of CSV file paths to convert")
    parser.add_argument("--output-dir", help="Where to write converted files (defaults to next to each source file)")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()

    if args.input_dir:
        if not os.path.isdir(args.input_dir):
            sys.exit(f"Input directory not found: {args.input_dir}")
        csv_files = [os.path.join(args.input_dir, f) for f in sorted(os.listdir(args.input_dir)) if f.lower().endswith(".csv")]
    elif args.files:
        csv_files = args.files
    else:
        try:
            csv_files = list(select_csv_files_gui())
        except Exception as e:
            sys.exit(f"No --input-dir or --files given, and the file-picker dialog failed "
                      f"(likely a headless environment): {e}")

    if not csv_files:
        sys.exit("No CSV files found to convert.")

    converted = []
    for csv_file in csv_files:
        try:
            converted.append(convert_csv_to_xlsx(csv_file, args.output_dir))
        except Exception as e:
            print(f"Error converting {csv_file}: {e}")

    print(f"\nConversion summary: {len(converted)} of {len(csv_files)} file(s) converted successfully.")
