#!/usr/bin/env python3
"""
pii_normalizer.py

Standardizes and validates PII fields commonly found in US data-breach
notification datasets: names, addresses, SSNs, ZIP codes, states, and
dates of birth. Produces a "PII - Personal Info" tag column summarizing
which sensitive fields are present in each row.

This is the first stage of the pipeline: raw, messy source data goes in;
a cleaned, consistently formatted, and tagged file comes out, ready for
the QC checks in qc_checks.py.

Key rules encoded here (matching real US SSN validity rules, not just
formatting):
  - SSNs starting with 9 are reclassified as ITINs, not SSNs.
  - SSNs starting with 666 or 000, with a "00" middle group, or a "0000"
    last group are treated as invalid/placeholder and dropped.
  - ZIP codes are normalized to 5 or 5+4 digit format regardless of
    whether the source used spaces, underscores, commas, or no separator.
  - Dates of birth are validated against a sane range (1900-today) and
    flagged with an "Is Minor" indicator.

Example:
    python pii_normalizer.py \
        --input ./sample_data/raw_breach_data.xlsx \
        --output ./output/cleaned.xlsx \
        --first-name-col "First Name" \
        --last-name-col "Last Name" \
        --address-col "Street Address" \
        --ssn-col "SSN" \
        --zip-col "Zip Code" \
        --state-col "State" \
        --dob-col "Date of Birth"
"""

import argparse
import os
import re
import sys
from datetime import datetime

import openpyxl
import pandas as pd

ABBREVIATIONS = {
    "east": "E", "north": "N", "south": "S", "west": "W",
    "northwest": "NW", "southeast": "SE", "floor": "Fl",
    "suite": "Ste", "p.o. box": "PO Box", "avenue": "Ave",
    "boulevard": "Blvd", "court": "Ct", "drive": "Dr",
    "circle": "Cir", "highway": "Hwy", "lane": "Ln",
    "parkway": "Pkwy", "place": "Pl", "road": "Rd",
    "street": "St", "route": "Rt", "apartment": "Apt",
}

SUFFIX_MAP = {
    "jr": "Jr", "sr": "Sr", "i": "I", "ii": "II", "iii": "III",
    "iv": "IV", "v": "V", "vi": "VI", "1st": "I", "2nd": "II",
    "3rd": "III", "4th": "IV",
}
TITLES = ["phd", "esq", "md"]

STATE_MAP = {
    "AE": "AE (U.S. Armed Forces-Europe)", "AK": "AK (Alaska)",
    "AL": "AL (Alabama)", "AP": "AP (U.S. Armed Forces-Pacific)",
    "AR": "AR (Arkansas)", "AZ": "AZ (Arizona)", "CA": "CA (California)",
    "CO": "CO (Colorado)", "CT": "CT (Connecticut)", "DC": "DC (District of Columbia)",
    "DE": "DE (Delaware)", "FL": "FL (Florida)", "FM": "FM (Micronesia)",
    "GA": "GA (Georgia)", "HI": "HI (Hawaii)", "IA": "IA (Iowa)",
    "ID": "ID (Idaho)", "IL": "IL (Illinois)", "IN": "IN (Indiana)",
    "KS": "KS (Kansas)", "KY": "KY (Kentucky)", "LA": "LA (Louisiana)",
    "MA": "MA (Massachusetts)", "MD": "MD (Maryland)", "ME": "ME (Maine)",
    "MI": "MI (Michigan)", "MN": "MN (Minnesota)", "MO": "MO (Missouri)",
    "MP": "MP (Northern Mariana Islands)", "MS": "MS (Mississippi)",
    "MT": "MT (Montana)", "NC": "NC (North Carolina)", "ND": "ND (North Dakota)",
    "NE": "NE (Nebraska)", "NH": "NH (New Hampshire)", "NJ": "NJ (New Jersey)",
    "NM": "NM (New Mexico)", "NV": "NV (Nevada)", "NY": "NY (New York)",
    "OH": "OH (Ohio)", "OK": "OK (Oklahoma)", "OR": "OR (Oregon)",
    "PA": "PA (Pennsylvania)", "PR": "PR (Puerto Rico)", "RI": "RI (Rhode Island)",
    "SC": "SC (South Carolina)", "SD": "SD (South Dakota)", "TN": "TN (Tennessee)",
    "TX": "TX (Texas)", "UT": "UT (Utah)", "VA": "VA (Virginia)",
    "VI": "VI (U.S. Virgin Islands)", "VT": "VT (Vermont)", "WA": "WA (Washington)",
    "WI": "WI (Wisconsin)", "WV": "WV (West Virginia)", "WY": "WY (Wyoming)",
}


def format_address_and_city(address):
    """Clean and standardize an address string (abbreviations, casing, ordinals)."""
    if pd.isna(address) or (isinstance(address, str) and not address.strip()):
        return None, "Unchanged"

    original_address = address.strip()
    special_chars_regex = r'[-~#$%\^*()_+=|\\}{\[\]\'":;/?><,.]'
    address = re.sub(special_chars_regex, " ", address)
    address = " ".join(address.split())

    for full, abbr in ABBREVIATIONS.items():
        address = re.sub(r"\b" + re.escape(full) + r"\b", abbr, address, flags=re.IGNORECASE)

    address = re.sub(r"(\d+)(st|nd|rd|th)", lambda m: m.group(1) + m.group(2).lower(), address, flags=re.IGNORECASE)

    def custom_capitalize(word):
        if len(word) == 2 and word.isupper():
            return word
        if re.match(r"^\d+[A-Z]$", word, re.IGNORECASE):
            return word.upper()
        return word.capitalize()

    cleaned_address = " ".join(custom_capitalize(word) for word in address.split()).strip()
    change_indicator = "Changed" if cleaned_address != original_address else "Unchanged"
    return cleaned_address, change_indicator


def _format_name_common(name_string):
    """Shared cleanup logic for first/last names: punctuation, suffixes, titles, casing."""
    if pd.isna(name_string) or (isinstance(name_string, str) and not name_string.strip()):
        return None, None

    cleaned_name = re.sub(r"[,.\u2019']", " ", name_string).strip()
    cleaned_name = " ".join(cleaned_name.split()).strip()
    suffix = None

    suffix_pattern = r"\s(jr|sr|i|ii|iii|iv|v|vi|1st|2nd|3rd|4th)[\.\s]*$"
    title_pattern = r"\s(phd|esq|md)[\.\s]*$"

    suffix_match = re.search(suffix_pattern, cleaned_name, re.IGNORECASE)
    if suffix_match:
        found_suffix = suffix_match.group(1).lower()
        suffix = SUFFIX_MAP.get(found_suffix, None)
        cleaned_name = cleaned_name[: suffix_match.start()].strip()

    title_match = re.search(title_pattern, cleaned_name, re.IGNORECASE)
    if title_match:
        cleaned_name = cleaned_name[: title_match.start()].strip()

    # Remove a single trailing initial-like letter, e.g. "Smith L" -> "Smith"
    cleaned_name = re.sub(r"\s[a-zA-Z]$", "", cleaned_name).strip()
    cleaned_name = re.sub(r"^(O')", "O ", cleaned_name, flags=re.IGNORECASE)
    cleaned_name = re.sub(r"[^\w\s-]", "", cleaned_name)
    cleaned_name = re.sub(r"\s+-\s+|\s+-|-\s+", "-", cleaned_name)
    cleaned_name = " ".join(cleaned_name.split())

    def capitalize_hyphenated(s):
        if "-" in s:
            return "-".join(part.capitalize() for part in s.split("-"))
        return s.capitalize()

    cleaned_name = " ".join(capitalize_hyphenated(word) for word in cleaned_name.split()).strip()

    mc_mac_pattern = r"\b(Mac|Mc)([a-z])"
    cleaned_name = re.sub(mc_mac_pattern, lambda m: m.group(1) + m.group(2).upper(), cleaned_name)

    return cleaned_name, suffix


def format_last_name(name_string):
    """Clean and format a last name, preserving hyphens."""
    return _format_name_common(name_string)


def format_first_name(name_string):
    """Clean a first name and split out a trailing middle initial and suffix."""
    if pd.isna(name_string) or (isinstance(name_string, str) and not name_string.strip()):
        return None, None, None

    cleaned_name = " ".join(str(name_string).split()).strip()
    suffix = None
    cleaned_name = re.sub(r"[,.\u2019']", " ", cleaned_name).strip()

    suffix_pattern = r"\s(jr|sr|i|ii|iii|iv|v|vi|1st|2nd|3rd|4th)[\.\s]*$"
    title_pattern = r"\s(phd|esq|md)[\.\s]*$"

    suffix_match = re.search(suffix_pattern, cleaned_name, re.IGNORECASE)
    if suffix_match:
        found_suffix = suffix_match.group(1).lower()
        suffix = SUFFIX_MAP.get(found_suffix, None)
        cleaned_name = cleaned_name[: suffix_match.start()].strip()

    title_match = re.search(title_pattern, cleaned_name, re.IGNORECASE)
    if title_match:
        cleaned_name = cleaned_name[: title_match.start()].strip()

    cleaned_name = re.sub(r"^(O')", "O ", cleaned_name, flags=re.IGNORECASE)
    cleaned_name = re.sub(r"[^\w\s-]", "", cleaned_name)
    cleaned_name = re.sub(r"[-]", " ", cleaned_name)
    cleaned_name = " ".join(cleaned_name.split())
    cleaned_name = " ".join(word.capitalize() for word in cleaned_name.split()).strip()

    mc_mac_pattern = r"\b(Mac|Mc)([a-z])"
    cleaned_name = re.sub(mc_mac_pattern, lambda m: m.group(1) + m.group(2).upper(), cleaned_name)

    name_parts = cleaned_name.split()
    first_name = name_parts[0] if name_parts else ""
    middle_initial = None

    if len(name_parts) > 1 and len(name_parts[1]) == 1 and name_parts[1].isalpha():
        if len(first_name) > 1:
            middle_initial = name_parts[1]
            first_name = " ".join(name_parts[0:1])
        elif len(name_parts) > 2 and len(name_parts[2]) == 1 and name_parts[2].isalpha():
            middle_initial = name_parts[2]
            first_name = " ".join(name_parts[0:2])
        else:
            first_name = " ".join(name_parts)
    else:
        first_name = " ".join(name_parts)

    return first_name, middle_initial, suffix


def format_ssn(ssn):
    """
    Format and validate a US SSN, applying real SSA validity rules:
    numbers starting with 9 are ITINs, not SSNs; 666/000-prefixed,
    00-middle, or 0000-last-group numbers are invalid placeholders.
    """
    if pd.isna(ssn) or not isinstance(ssn, str):
        return None, None

    ssn_trimmed = ssn.strip()
    ssn_cleaned = re.sub(r"[^0-9]", "", ssn_trimmed)

    if len(ssn_cleaned) == 9:
        formatted_ssn = f"{ssn_cleaned[0:3]}-{ssn_cleaned[3:5]}-{ssn_cleaned[5:9]}"
    elif re.match(r"^\d{3}-\d{2}-\d{4}$", ssn_trimmed):
        formatted_ssn = ssn_trimmed
    else:
        return None, None

    ssn_num_part = re.sub(r"[^0-9]", "", formatted_ssn)

    if ssn_num_part.startswith("9"):
        return None, formatted_ssn  # reclassified as ITIN
    if ssn_num_part.startswith("666"):
        return None, None
    if ssn_num_part.startswith("000"):
        return None, None
    if ssn_num_part[3:5] == "00":
        return None, None
    if ssn_num_part[5:9] == "0000":
        return None, None

    return formatted_ssn, None


def format_zip(zip_string):
    """Normalize ZIP codes in various input formats to standard 5 or 5+4 digit form."""
    if pd.isna(zip_string) or (isinstance(zip_string, str) and not zip_string.strip()):
        return None

    trimmed_zip = str(zip_string).strip()
    cleaned_zip = re.sub(r"[^0-9-]", "", trimmed_zip)

    if "_" in trimmed_zip or "," in trimmed_zip:
        cleaned_zip_no_punct = re.sub(r"[^0-9]", "", trimmed_zip)
        if len(cleaned_zip_no_punct) == 9:
            return f"{cleaned_zip_no_punct[:5]}-{cleaned_zip_no_punct[5:]}"

    match_space = re.match(r"^(\d{5})\s+(\d{4})$", trimmed_zip)
    if match_space:
        return f"{match_space.group(1)}-{match_space.group(2)}"

    match_no_separator = re.match(r"^(\d{9})$", cleaned_zip)
    if match_no_separator:
        return f"{match_no_separator.group(1)[:5]}-{match_no_separator.group(1)[5:]}"

    match_standard = re.match(r"^(\d{5})(-\d{4})?$", cleaned_zip)
    if match_standard:
        main_zip = match_standard.group(1)
        plus4_zip = match_standard.group(2) if match_standard.group(2) else ""
        return f"{main_zip}{plus4_zip}"

    return None


def format_state(state_string):
    """Expand a 2-letter state abbreviation to its full descriptive name."""
    if pd.isna(state_string) or (isinstance(state_string, str) and not state_string.strip()):
        return None
    state_abbr = state_string.strip().upper()
    return STATE_MAP.get(state_abbr, state_string)


def format_dob(dob_string):
    """Validate and standardize a date of birth; flag minors (born on/after 2008-06-01)."""
    if pd.isna(dob_string) or (isinstance(dob_string, str) and not dob_string.strip()):
        return None, None

    trimmed_dob = str(dob_string).strip()
    try:
        parsed_date = pd.to_datetime(trimmed_dob, errors="raise")
        min_date = datetime(1900, 1, 1)
        today = datetime.today()

        if parsed_date < min_date or parsed_date > today:
            return None, None

        is_minor_date = datetime(2008, 6, 1)
        is_minor = "Yes" if parsed_date >= is_minor_date else ""
        formatted_date = parsed_date.strftime("%m/%d/%Y")
        return formatted_date, is_minor
    except (ValueError, TypeError):
        return None, None


def create_pii_tag(row):
    """Build a semicolon-delimited tag string summarizing which PII fields are present."""
    tags = []
    if pd.notna(row.get("correctedSSN")):
        tags.append("Full Social Security Number")
    if pd.notna(row.get("ITIN")):
        tags.append("ITIN")
    if pd.notna(row.get("correctedDOB")):
        tags.append("Date of Birth")
    return ";".join(tags) if tags else None


def process_file(input_path, output_path, first_name_col=None, last_name_col=None,
                  address_col=None, ssn_col=None, zip_col=None, state_col=None, dob_col=None):
    file_extension = os.path.splitext(input_path)[1].lower()

    if file_extension in (".xlsx", ".xls"):
        df = pd.read_excel(input_path, dtype=str)
    elif file_extension == ".csv":
        df = pd.read_csv(input_path, dtype=str)
    else:
        sys.exit("Unsupported file format. Please provide a .xlsx, .xls, or .csv file.")

    new_columns_to_add = {}
    extra_columns_to_add = []

    if first_name_col:
        if first_name_col not in df.columns:
            sys.exit(f"First name column '{first_name_col}' not found.")
        df[["correctedFirstName", "MiddleInitial", "first_name_suffix"]] = df[first_name_col].apply(
            lambda x: pd.Series(format_first_name(x))
        )
        new_columns_to_add[first_name_col] = ["correctedFirstName", "MiddleInitial"]
        extra_columns_to_add.append("first_name_suffix")

    if last_name_col:
        if last_name_col not in df.columns:
            sys.exit(f"Last name column '{last_name_col}' not found.")
        df[["correctedLastName", "last_name_suffix"]] = df[last_name_col].apply(
            lambda x: pd.Series(format_last_name(x))
        )
        new_columns_to_add[last_name_col] = ["correctedLastName"]
        extra_columns_to_add.append("last_name_suffix")

    suffix_columns = [col for col in extra_columns_to_add if "suffix" in col]
    if suffix_columns:
        df["Suffix"] = df[suffix_columns].apply(
            lambda row: " ".join(row.dropna().astype(str)), axis=1
        ).str.strip().replace("", None)
        df.drop(columns=suffix_columns, inplace=True)

    if address_col:
        if address_col not in df.columns:
            sys.exit(f"Address column '{address_col}' not found.")
        df[["correctedAddress", "addressChangeIndicator"]] = df[address_col].apply(
            lambda x: pd.Series(format_address_and_city(x))
        )
        new_columns_to_add[address_col] = ["correctedAddress", "addressChangeIndicator"]

    if ssn_col:
        if ssn_col not in df.columns:
            sys.exit(f"SSN column '{ssn_col}' not found.")
        df[["correctedSSN", "ITIN"]] = df[ssn_col].apply(lambda x: pd.Series(format_ssn(x)))
        new_columns_to_add[ssn_col] = ["correctedSSN"]
        extra_columns_to_add.append("ITIN")

    if zip_col:
        if zip_col not in df.columns:
            sys.exit(f"Zip code column '{zip_col}' not found.")
        df["correctedZip"] = df[zip_col].apply(format_zip)
        new_columns_to_add[zip_col] = ["correctedZip"]

    if state_col:
        if state_col not in df.columns:
            sys.exit(f"State column '{state_col}' not found.")
        df["correctedState"] = df[state_col].apply(format_state)
        new_columns_to_add[state_col] = ["correctedState"]

    if dob_col:
        if dob_col not in df.columns:
            sys.exit(f"Date of Birth column '{dob_col}' not found.")
        df[["correctedDOB", "Is Minor"]] = df[dob_col].apply(lambda x: pd.Series(format_dob(x)))
        new_columns_to_add[dob_col] = ["correctedDOB", "Is Minor"]

    df["PII - Personal Info"] = df.apply(create_pii_tag, axis=1)

    flat_new_cols = [c for col_list in new_columns_to_add.values() for c in col_list]
    reserved_cols = flat_new_cols + [c for c in ["Suffix", "ITIN", "PII - Personal Info"] if c in df.columns]
    original_columns = list(df.columns.drop(reserved_cols))

    ordered_columns = []
    for col in original_columns:
        ordered_columns.append(col)
        if col in new_columns_to_add:
            ordered_columns.extend(new_columns_to_add[col])

    if "Suffix" in df.columns and "Suffix" not in ordered_columns:
        ordered_columns.append("Suffix")
    if "ITIN" in df.columns and "ITIN" not in ordered_columns:
        ordered_columns.append("ITIN")
    if "PII - Personal Info" in df.columns:
        ordered_columns.append("PII - Personal Info")

    df = df[ordered_columns]

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
        worksheet = writer.sheets["Sheet1"]
        for col_idx in range(1, len(df.columns) + 1):
            worksheet.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 20
            for row_idx in range(1, len(df) + 2):
                worksheet.cell(row=row_idx, column=col_idx).number_format = "@"

    print(f"Processing complete. Results saved to '{output_path}'.")


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Path to source .xlsx/.xls/.csv file")
    parser.add_argument("--output", required=True, help="Path to write the cleaned .xlsx file")
    parser.add_argument("--first-name-col", help="Column name containing first names")
    parser.add_argument("--last-name-col", help="Column name containing last names")
    parser.add_argument("--address-col", help="Column name containing street addresses")
    parser.add_argument("--ssn-col", help="Column name containing SSNs")
    parser.add_argument("--zip-col", help="Column name containing ZIP codes")
    parser.add_argument("--state-col", help="Column name containing state abbreviations")
    parser.add_argument("--dob-col", help="Column name containing dates of birth")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if not os.path.exists(args.input):
        sys.exit(f"Input file not found: {args.input}")
    process_file(
        args.input, args.output,
        first_name_col=args.first_name_col, last_name_col=args.last_name_col,
        address_col=args.address_col, ssn_col=args.ssn_col, zip_col=args.zip_col,
        state_col=args.state_col, dob_col=args.dob_col,
    )
