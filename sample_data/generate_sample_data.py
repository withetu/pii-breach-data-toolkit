#!/usr/bin/env python3
"""
generate_sample_data.py

Creates a small synthetic breach-notification-style dataset so the full
pipeline (pii_normalizer -> qc_checks -> build_dashboard, plus
name_splitter and the CSV converters) can be run end-to-end without any
real data. All names, SSNs, and addresses below are fabricated.

Example:
    python generate_sample_data.py --output-dir ./sample_data
"""

import argparse
import os

import pandas as pd


def generate(output_dir):
    os.makedirs(output_dir, exist_ok=True)

    # Deliberately includes: a duplicate-SSN pair, an SSN starting with 9
    # (should become an ITIN), an invalid ZIP, a reversed name pair
    # (Alice Rowan / Rowan Alice), a likely-typo'd first name (Jon/John),
    # a minor whose "Is Minor" tag is wrong, and messy raw name formats
    # for the name_splitter demo.
    rows = [
        {"Document": "DOC-001", "First Name": "john", "Last Name": "smith",
         "Street Address": "123 north  main street", "Social Security Number (SSN)": "123456789",
         "Zip Code": "94105", "State": "CA", "Date of Birth": "05/12/1985"},
        {"Document": "DOC-002", "First Name": "Jon", "Last Name": "Smith",
         "Street Address": "123 N Main St", "Social Security Number (SSN)": "123-45-6789",
         "Zip Code": "941059999", "State": "CA", "Date of Birth": "05/12/1985"},
        {"Document": "DOC-003", "First Name": "Alice", "Last Name": "Rowan",
         "Street Address": "45 west  oak ave", "Social Security Number (SSN)": "987654321",
         "Zip Code": "10001", "State": "NY", "Date of Birth": "11/02/2010"},
        {"Document": "DOC-004", "First Name": "Rowan", "Last Name": "Alice",
         "Street Address": "45 W Oak Ave", "Social Security Number (SSN)": "999-88-7777",
         "Zip Code": "10001-1234", "State": "NY", "Date of Birth": "07/22/1970"},
        {"Document": "DOC-005", "First Name": "Maria", "Last Name": "O'Connell",
         "Street Address": "9 SUITE 400 PARK PLACE", "Social Security Number (SSN)": "666123456",
         "Zip Code": "abcde", "State": "TX", "Date of Birth": "13/40/2050"},
    ]
    df = pd.DataFrame(rows)
    raw_path = os.path.join(output_dir, "raw_breach_data.xlsx")
    df.to_excel(raw_path, index=False)

    # A separate file with a single "Full Name" column for name_splitter.py
    full_names = pd.DataFrame({
        "Full Name": [
            "Smith, John A",
            "Maria O'Connell",
            "van der Berg, Anna",
            "Alice Rowan",
            "patrick mcdonald jr",
        ]
    })
    full_names_path = os.path.join(output_dir, "full_names.xlsx")
    full_names.to_excel(full_names_path, index=False)

    # A couple of loose CSVs with leading zeros, for the converter demos
    csv_dir = os.path.join(output_dir, "raw_csvs")
    os.makedirs(csv_dir, exist_ok=True)
    pd.DataFrame({"ID": ["00123", "00456"], "Zip": ["07030", "00501"]}).to_csv(
        os.path.join(csv_dir, "sample_batch_1.csv"), index=False
    )
    pd.DataFrame({"ID": ["00789"], "Zip": ["02108"]}).to_csv(
        os.path.join(csv_dir, "sample_batch_2.csv"), index=False
    )

    print(f"Sample data written to: {output_dir}")
    print(f"  - {raw_path}")
    print(f"  - {full_names_path}")
    print(f"  - {csv_dir}/ (2 CSV files)")


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", default="./sample_data", help="Where to write sample files")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    generate(args.output_dir)
