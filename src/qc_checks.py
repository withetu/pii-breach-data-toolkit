#!/usr/bin/env python3
"""
qc_checks.py

Quality-control checks for cleaned breach-notification data (the output of
pii_normalizer.py / name_splitter.py). Three families of checks, each
written to its own sheet in the output workbook:

  1. Consistency checks (--consistency): configurable "one X, many Y" /
     "many X, one Y" relationship checks across identifier columns (SSN,
     DOB, passport, driver's license, address, email, phone, ITIN, ...).
     The full set is defined in CHECK_MAP below and can be edited without
     touching any function logic.

  2. Format & fuzzy-match cleanup checks (--cleanup): invalid ZIP/SSN/DOB/
     phone/address formatting, reversed name pairs (John Doe vs Doe John),
     identical first/last names, and Soundex + prefix fuzzy matching to
     surface likely-duplicate first or last names (e.g. "Jon Smith" vs
     "John Smith") using a Disjoint Set Union to cluster transitively
     related matches efficiently on large datasets.

  3. Tag-logic checks (--tag-logic): cross-checks that a row's
     "PII - Personal Info" tag column actually agrees with which PII
     fields are populated (e.g. an SSN is present but not tagged, or a
     minor-birthdate row isn't flagged "Is Minor").

Example:
    # Run everything
    python qc_checks.py --input ./sample_data/cleaned.xlsx --output ./output/qc_report.xlsx --all

    # Run just the fuzzy/format cleanup checks
    python qc_checks.py --input ./sample_data/cleaned.xlsx --output ./output/qc_report.xlsx --cleanup

    # Run one specific named check
    python qc_checks.py --input ./sample_data/cleaned.xlsx --output ./output/qc_report.xlsx --check Invalid_SSN
"""

import argparse
import os
import re
import sys
import unicodedata
from collections import defaultdict

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import NamedStyle
from tqdm import tqdm

# -----------------------------------------------------------------------
# Consistency check definitions: check_name -> (col1, col2, direction)
# "1-to-many"  = does one value of col1 map to multiple values of col2?
# "many-to-1"  = does one value of col2 map to multiple values of col1?
# Edit this map to match your dataset's column names — nothing else in
# the script needs to change.
# -----------------------------------------------------------------------
CHECK_MAP = {
    "1NameManyDLn":          ("Driver License Number", "Full Name", "many-to-1"),
    "1DLnManyName":          ("Driver License Number", "Full Name", "1-to-many"),
    "1NameManyDOB":          ("Date of Birth", "Full Name", "many-to-1"),
    "1DOBManyName":          ("Date of Birth", "Full Name", "1-to-many"),
    "1DOBManySSN":           ("Date of Birth", "Social Security Number (SSN)", "1-to-many"),
    "1SSNManyDOB":           ("Date of Birth", "Social Security Number (SSN)", "many-to-1"),
    "1NameManyPassport":     ("Passport Number", "Full Name", "1-to-many"),
    "1PassportManyName":     ("Passport Number", "Full Name", "many-to-1"),
    "1SSNManyName":          ("Social Security Number (SSN)", "Full Name", "1-to-many"),
    "1NameManySSN":          ("Social Security Number (SSN)", "Full Name", "many-to-1"),
    "1NameManyITIN":         ("Full Name", "Individual Taxpayer Identification Number (ITIN)", "1-to-many"),
    "1ITINManyName":         ("Full Name", "Individual Taxpayer Identification Number (ITIN)", "many-to-1"),
    "1AddressManyCity":      ("Street Address", "City", "1-to-many"),
    "1AddressManyState":     ("Street Address", "State", "1-to-many"),
    "1AddressManyZip":       ("Street Address", "Zip Code", "1-to-many"),
    "1ZipManyCity":          ("Zip Code", "City", "1-to-many"),
    "1ZipManyState":         ("Zip Code", "State", "1-to-many"),
    "1AddressManyName":      ("Street Address", "Full Name", "1-to-many"),
    "1NameManyAddress":      ("Street Address", "Full Name", "many-to-1"),
    "1EmailManyName":        ("Email Address", "Full Name", "1-to-many"),
    "1NameManyEmail":        ("Email Address", "Full Name", "many-to-1"),
    "1PhoneManyName":        ("Phone Number", "Full Name", "1-to-many"),
    "1NameManyPhone":        ("Phone Number", "Full Name", "many-to-1"),
    "1OtherGovtIDManyNames": ("Other Government Identification Number", "Full Name", "1-to-many"),
    "1NameManyOtherGovtID":  ("Other Government Identification Number", "Full Name", "many-to-1"),
    "1StateManyZip":         ("State", "Zip Code", "1-to-many"),
}


# -----------------------------------------------------------------------
# Core helpers
# -----------------------------------------------------------------------
def run_check(df, col1, col2, check_type):
    missing = [c for c in (col1, col2) if c not in df.columns]
    if missing:
        raise KeyError(f"column(s) not found in input: {', '.join(missing)}")
    valid_rows = df[df[col1].notna() & df[col2].notna()]
    if check_type == "1-to-many":
        group_counts = valid_rows.groupby(col1)[col2].nunique()
        keys_with_multiple = group_counts[group_counts > 1].index
        return valid_rows[valid_rows[col1].isin(keys_with_multiple)][[col1, col2]].drop_duplicates()
    elif check_type == "many-to-1":
        group_counts = valid_rows.groupby(col2)[col1].nunique()
        keys_with_multiple = group_counts[group_counts > 1].index
        return valid_rows[valid_rows[col2].isin(keys_with_multiple)][[col1, col2]].drop_duplicates()
    else:
        raise ValueError("Invalid check type")


def apply_text_format(wb, sheet_name):
    ws = wb[sheet_name]
    if "text_format" not in wb.named_styles:
        text_style = NamedStyle(name="text_format")
        text_style.number_format = "@"
        wb.add_named_style(text_style)
    for row in ws.iter_rows():
        for cell in row:
            cell.style = "text_format"


def save_result(output_file, sheet_name, df):
    """Append a result DataFrame as a new sheet, preserving text formatting (leading zeros etc.)."""
    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a" if os.path.exists(output_file) else "w") as writer:
        df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    wb = load_workbook(output_file)
    apply_text_format(wb, sheet_name[:31])
    wb.save(output_file)


def run_all_consistency_checks(df, output_file):
    summary = []
    for check_name, (col1, col2, check_type) in CHECK_MAP.items():
        try:
            result_df = run_check(df, col1, col2, check_type)
            if not result_df.empty:
                save_result(output_file, check_name, result_df)
            summary.append((check_name, len(result_df)))
        except Exception as e:
            summary.append((check_name, f"Error: {e}"))
    return summary


def print_summary(summary):
    print("\n====== SUMMARY REPORT ======")
    for check, result in summary:
        print(f"{check}: {result} row(s)")
    print("============================")


# -----------------------------------------------------------------------
# Format cleanup checks
# -----------------------------------------------------------------------
def invalid_zip(df):
    if "Zip Code" not in df or "Document" not in df:
        print("Skipping Invalid_Zip: 'Zip Code' or 'Document' column not found.")
        return pd.DataFrame()
    temp = df[["Zip Code", "Document"]].dropna(subset=["Zip Code"])
    temp = temp[temp["Zip Code"].astype(str).str.strip() != ""]
    bad_mask = ~temp["Zip Code"].astype(str).str.match(r"^\d{5}(-\d{4})?$") | \
        temp["Zip Code"].astype(str).str.contains(r"[^0-9\-]")
    return temp[bad_mask]


def invalid_ssn(df):
    if "Social Security Number (SSN)" not in df.columns or "Document" not in df.columns:
        print("Skipping Invalid_SSN: required columns not found.")
        return pd.DataFrame()

    temp = df[["Social Security Number (SSN)", "Document"]].copy()
    temp = temp.dropna(subset=["Social Security Number (SSN)"])
    temp = temp[temp["Social Security Number (SSN)"].astype(str).str.strip() != ""]

    pattern = r"^(?!000|666|9\d\d)\d{3}[\u002D\u2010-\u2014](?!00)\d{2}[\u002D\u2010-\u2014](?!0000)\d{4}$"
    bad_mask = ~temp["Social Security Number (SSN)"].astype(str).str.match(pattern, na=False) | \
        temp["Social Security Number (SSN)"].astype(str).str.contains(r"[^0-9\u002D\u2010-\u2014]", na=False)
    return temp[bad_mask]


def ssn_starts_with_9(df):
    if "Social Security Number (SSN)" not in df or "Document" not in df:
        print("Skipping SSN_StartsWith9: required columns not found.")
        return pd.DataFrame()
    temp = df[["Social Security Number (SSN)", "Document"]].dropna(subset=["Social Security Number (SSN)"])
    temp = temp[temp["Social Security Number (SSN)"].astype(str).str.strip() != ""]
    mask = temp["Social Security Number (SSN)"].astype(str).str.startswith("9")
    return temp[mask]


def invalid_dob(df):
    if "Date of Birth" not in df.columns or "Document" not in df.columns:
        print("Skipping Invalid_DOB: required columns not found.")
        return pd.DataFrame()

    temp = df[["Date of Birth", "Document"]].copy()
    temp = temp.dropna(subset=["Date of Birth"])
    temp = temp[temp["Date of Birth"].astype(str).str.strip() != ""]

    parsed_dob = pd.to_datetime(temp["Date of Birth"], format="%m/%d/%Y", errors="coerce")
    invalid_format_mask = parsed_dob.isna()
    before_1900_mask = (~invalid_format_mask) & (parsed_dob < pd.Timestamp("1900-01-01"))
    current_date = pd.Timestamp.now().normalize()
    in_future_mask = (~invalid_format_mask) & (parsed_dob.dt.normalize() > current_date)

    bad_mask = invalid_format_mask | before_1900_mask | in_future_mask
    return temp[bad_mask]


def invalid_phone(df):
    if "Phone Number" not in df or "Document" not in df:
        print("Skipping Invalid_Phone: required columns not found.")
        return pd.DataFrame()
    temp = df[["Phone Number", "Document"]].dropna(subset=["Phone Number"])
    temp = temp[temp["Phone Number"].astype(str).str.strip() != ""]
    bad_mask = ~temp["Phone Number"].astype(str).str.match(r"^\d{3}-\d{3}-\d{4}$") | \
        temp["Phone Number"].astype(str).str.contains(r"[^0-9\-]")
    return temp[bad_mask]


def invalid_address(df):
    if "Street Address" not in df or "Full Name" not in df:
        print("Skipping Invalid_Address: required columns not found.")
        return pd.DataFrame()

    keywords = [
        "East", "West", "North", "South", "Northwest", "Southeast",
        "Floor", "Suite", "P.O. Box", "Place", "Apartment", ":",
        "Avenue", "Boulevard", "Court", "Drive", "Circle", "Highway",
        "Lane", "Street", "Road", "Parkway",
    ]
    pattern = re.compile(r"\b(?:" + "|".join(re.escape(k) for k in keywords) + r")\b", flags=re.IGNORECASE)
    filtered_df = df[df["Street Address"].str.contains(pattern, na=False)]
    return filtered_df[["Full Name", "Street Address"]].astype(str)


def same_or_similar_names(df):
    if "First Name" not in df or "Last Name" not in df:
        print("Skipping Same/Similar Name check: required columns not found.")
        return pd.DataFrame()
    df = df.copy()
    df["First Name_lower"] = df["First Name"].astype(str).str.lower().str.strip()
    df["Last Name_lower"] = df["Last Name"].astype(str).str.lower().str.strip()
    matches = df[df["First Name_lower"] == df["Last Name_lower"]]
    return matches[["First Name", "Last Name"]].drop_duplicates()


def reverse_name_pairs(df):
    """
    Finds reverse name pairs (e.g. "John Doe" vs "Doe John") without an
    expensive self-merge: builds forward/reverse (first, last) tuple sets
    and takes the intersection, which stays cheap even on large datasets.
    """
    if "First Name" not in df.columns or "Last Name" not in df.columns:
        print("Skipping Reverse Name check: required columns not found.")
        return pd.DataFrame()

    df_processed = df.copy()
    df_processed["First Name"] = df_processed["First Name"].astype(str).str.strip()
    df_processed["Last Name"] = df_processed["Last Name"].astype(str).str.strip()

    casing_map = {}
    for _, row in df_processed.iterrows():
        key = (row["First Name"].lower(), row["Last Name"].lower())
        if key not in casing_map:
            casing_map[key] = (row["First Name"], row["Last Name"])

    all_pairs, reverse_pairs = set(), set()
    for _, row in df_processed.iterrows():
        fn, ln = row["First Name"].lower(), row["Last Name"].lower()
        all_pairs.add((fn, ln))
        reverse_pairs.add((ln, fn))

    matching_tuples = all_pairs.intersection(reverse_pairs)
    canonical_pairs = {tuple(sorted(t)) for t in matching_tuples}

    results = []
    for name1_lower, name2_lower in canonical_pairs:
        original_pair = casing_map.get((name1_lower, name2_lower))
        first, last = original_pair if original_pair else (name1_lower.capitalize(), name2_lower.capitalize())
        results.append({"First_Last Name": f"{first} {last}", "Last_First Name": f"{last} {first}"})

    final_result = pd.DataFrame(results)
    if not final_result.empty:
        final_result = final_result.sort_values(by=["First_Last Name"])
    return final_result


class DSU:
    """Disjoint Set Union (union-find), used to cluster transitively-linked fuzzy name matches."""

    def __init__(self, n):
        self.parent = list(range(n))
        self.rank = [0] * n

    def find(self, i):
        if self.parent[i] == i:
            return i
        self.parent[i] = self.find(self.parent[i])
        return self.parent[i]

    def union(self, i, j):
        root_i, root_j = self.find(i), self.find(j)
        if root_i != root_j:
            if self.rank[root_i] < self.rank[root_j]:
                self.parent[root_i] = root_j
            elif self.rank[root_i] > self.rank[root_j]:
                self.parent[root_j] = root_i
            else:
                self.parent[root_j] = root_i
                self.rank[root_i] += 1
            return True
        return False


def soundex(name):
    """Computes the Soundex phonetic code for a name; handles accented characters."""
    if not isinstance(name, str) or not name:
        return "0000"

    name = "".join(c for c in unicodedata.normalize("NFD", name) if not unicodedata.combining(c))
    name = re.sub(r"[^A-Z]", "", name.upper())
    if not name:
        return "0000"

    soundex_map = {
        "B": "1", "F": "1", "P": "1", "V": "1",
        "C": "2", "G": "2", "J": "2", "K": "2", "Q": "2", "S": "2", "X": "2", "Z": "2",
        "D": "3", "T": "3",
        "L": "4",
        "M": "5", "N": "5",
        "R": "6",
    }

    code = [name[0]]
    prev_digit = ""
    for char in name[1:]:
        digit = soundex_map.get(char, "")
        if char in "AEIOUHWY":
            prev_digit = ""
        else:
            if digit and digit != prev_digit:
                code.append(digit)
            prev_digit = digit if digit else ""
        if len(code) == 4:
            break

    return "".join(code).ljust(4, "0")[:4]


def normalize_name(name):
    """Lowercase, strip periods, and collapse whitespace."""
    if not isinstance(name, str) or not name:
        return ""
    return re.sub(r"\s+", " ", name.lower().replace(".", "")).strip()


def get_first_word_normalized(name):
    """Normalize a name and return just its first word (handles hyphens/apostrophes as separators)."""
    if not isinstance(name, str) or not name:
        return ""
    normalized = "".join(c for c in unicodedata.normalize("NFD", name) if not unicodedata.combining(c)).lower()
    normalized = normalized.replace("'", " ").replace("-", " ")
    normalized = re.sub(r"\s+", " ", normalized).strip()
    return normalized.split(" ")[0] if normalized else ""


def _cluster_fuzzy_matches(df_unique, group_col, prefix_col, soundex_col, name_cols, label_col_name, disable_progress=False):
    """Shared clustering routine used by both find_similar_first_names and find_similar_last_names."""
    results = []
    group_id = 1
    grouped = df_unique.groupby(group_col)

    for _, group in tqdm(grouped, desc=f"Clustering by {group_col}", disable=disable_progress):
        if len(group) < 2:
            continue
        for _, sub_group in group.groupby([prefix_col, soundex_col]):
            if len(sub_group) < 2:
                continue

            idx_map = {orig_idx: i for i, orig_idx in enumerate(sub_group.index)}
            dsu = DSU(len(sub_group))
            for i_loc in range(len(sub_group)):
                for j_loc in range(i_loc + 1, len(sub_group)):
                    dsu.union(idx_map[sub_group.index[i_loc]], idx_map[sub_group.index[j_loc]])

            clusters = defaultdict(list)
            for i in range(len(sub_group)):
                clusters[dsu.find(i)].append(sub_group.index[i])

            for members in clusters.values():
                if len(members) >= 2:
                    matched_df = df_unique.loc[members]
                    results.append(pd.DataFrame({
                        "Group ID": [f"Group {group_id}"] + [""] * (len(matched_df) - 1),
                        "First Name": matched_df[name_cols[0]].values,
                        "Last Name": matched_df[name_cols[1]].values,
                        f"Soundex ({label_col_name})": matched_df[soundex_col].values,
                        f"First 2 Chars ({label_col_name})": matched_df[prefix_col].values,
                        "Match Type": ["Soundex + Prefix"] * len(matched_df),
                    }))
                    group_id += 1

    return pd.concat(results, ignore_index=True) if results else pd.DataFrame()


def find_similar_first_names(df):
    """Fuzzy-match rows with the same last name but likely-typo'd first names (e.g. Jon vs John)."""
    col1, col2 = "First Name", "Last Name"
    if col1 not in df.columns or col2 not in df.columns:
        print("Skipping Similar First Name check: required columns not found.")
        return pd.DataFrame()

    df_processed = df[[col1, col2]].dropna().copy()
    df_processed = df_processed[~df_processed[col1].str.contains("unknown", case=False, na=False)]
    df_processed[col1] = df_processed[col1].str.strip()
    df_processed[col2] = df_processed[col2].str.strip()

    df_processed["key"] = df_processed[col1].apply(normalize_name) + "||" + df_processed[col2].apply(normalize_name)
    df_unique = df_processed.drop_duplicates(subset="key").reset_index(drop=True)

    df_unique["last_lower"] = df_unique[col2].apply(normalize_name)
    df_unique["first_word_normalized"] = df_unique[col1].apply(get_first_word_normalized)
    df_unique["first_word_prefix_2char"] = df_unique["first_word_normalized"].str[:2].str.lower()
    df_unique["first_word_soundex"] = df_unique["first_word_normalized"].apply(soundex)

    return _cluster_fuzzy_matches(
        df_unique, group_col="last_lower", prefix_col="first_word_prefix_2char",
        soundex_col="first_word_soundex", name_cols=(col1, col2), label_col_name="First Word",
    )


def find_similar_last_names(df):
    """Fuzzy-match rows with the same first name but likely-typo'd last names."""
    col1, col2 = "First Name", "Last Name"
    if col1 not in df.columns or col2 not in df.columns:
        print("Skipping Similar Last Name check: required columns not found.")
        return pd.DataFrame()

    df_processed = df[[col1, col2]].dropna().copy()
    df_processed[col1] = df_processed[col1].str.strip()
    df_processed[col2] = df_processed[col2].str.strip()

    df_processed["exact_key"] = df_processed[col1].str.lower() + "||" + df_processed[col2].str.lower()
    df_unique = df_processed.drop_duplicates(subset="exact_key").reset_index(drop=True)

    df_unique["norm_first_name"] = df_unique[col1].apply(normalize_name)
    df_unique["last_name_first_word_normalized"] = df_unique[col2].apply(get_first_word_normalized)
    df_unique["last_name_prefix_2char"] = df_unique["last_name_first_word_normalized"].str[:2].str.lower()
    df_unique["last_name_soundex"] = df_unique["last_name_first_word_normalized"].apply(soundex)

    return _cluster_fuzzy_matches(
        df_unique, group_col="norm_first_name", prefix_col="last_name_prefix_2char",
        soundex_col="last_name_soundex", name_cols=(col1, col2), label_col_name="Last Name First Word",
    )


def run_all_cleanup_checks(df, output_file):
    checks = {
        "Invalid_Zip": invalid_zip,
        "Invalid_SSN": invalid_ssn,
        "SSN_StartsWith9": ssn_starts_with_9,
        "Invalid_DOB": invalid_dob,
        "Invalid_Phone": invalid_phone,
        "Invalid_Address": invalid_address,
        "Reverse_Name_Pairs": reverse_name_pairs,
        "Same_First_Last_Name": same_or_similar_names,
        "Similar_First_Name": find_similar_first_names,
        "Similar_Last_Name": find_similar_last_names,
    }
    summary = []
    for name, func in checks.items():
        try:
            result = func(df)
            if not result.empty:
                save_result(output_file, name, result)
            summary.append((name, len(result)))
        except Exception as e:
            summary.append((name, f"Error: {e}"))
    return summary


# -----------------------------------------------------------------------
# Tag-logic checks: does the "PII - Personal Info" tag column agree with
# which PII fields are actually populated on each row?
# -----------------------------------------------------------------------
def check_minor_dob_mismatch(df):
    if "Date of Birth" not in df or "Is Minor" not in df:
        return pd.DataFrame()
    temp = df[["Date of Birth", "Is Minor", "Document"]].dropna(subset=["Date of Birth"]).copy()
    temp["DOB_parsed"] = pd.to_datetime(temp["Date of Birth"], errors="coerce")
    mask = (temp["DOB_parsed"] >= pd.Timestamp("2007-06-01")) & \
        (temp["Is Minor"].fillna("").str.lower().str.strip() != "yes")
    return temp.loc[mask, ["Document", "Date of Birth", "Is Minor"]]


def check_ssn_tag_mismatch(df):
    if "Social Security Number (SSN)" not in df or "PII - Personal Info" not in df:
        return pd.DataFrame()
    ssn_present = df["Social Security Number (SSN)"].fillna("").str.strip() != ""
    tag_present = df["PII - Personal Info"].str.contains("Full Social Security Number", na=False)
    mismatch_mask = (ssn_present & ~tag_present) | (~ssn_present & tag_present)
    return df.loc[mismatch_mask, ["Document", "Social Security Number (SSN)", "PII - Personal Info"]]


def check_dob_tag_mismatch(df):
    if "Date of Birth" not in df or "PII - Personal Info" not in df:
        return pd.DataFrame()
    dob_present = df["Date of Birth"].fillna("").str.strip() != ""
    tag_present = df["PII - Personal Info"].str.contains("Date of Birth", na=False)
    mismatch_mask = (dob_present & ~tag_present) | (~dob_present & tag_present)
    return df.loc[mismatch_mask, ["Document", "Date of Birth", "PII - Personal Info"]]


def check_driverlicense_tag_mismatch(df):
    if "Driver License Number" not in df or "PII - Personal Info" not in df:
        return pd.DataFrame()
    dl_present = df["Driver License Number"].fillna("").str.strip() != ""
    tag_present = df["PII - Personal Info"].str.contains(r";?Driver(?:s)? License Number;?", na=False, regex=True)
    mismatch_mask = (dl_present & ~tag_present) | (~dl_present & tag_present)
    return df.loc[mismatch_mask, ["Document", "Driver License Number", "PII - Personal Info"]]


def check_itin_tag_mismatch(df):
    col = "Individual Taxpayer Identification Number (ITIN)"
    if col not in df or "PII - Personal Info" not in df:
        return pd.DataFrame()
    itin_present = df[col].fillna("").str.strip() != ""
    tag_present = df["PII - Personal Info"].str.contains(r";?ITIN;?", na=False, regex=True)
    mismatch_mask = (itin_present & ~tag_present) | (~itin_present & tag_present)
    return df.loc[mismatch_mask, ["Document", col, "PII - Personal Info"]]


def check_stateid_tag_mismatch(df):
    if "State ID Number" not in df or "PII - Personal Info" not in df:
        return pd.DataFrame()
    sid_present = df["State ID Number"].fillna("").str.strip() != ""
    tag_present = df["PII - Personal Info"].str.contains(r";?State ID Number;?", na=False, regex=True)
    mismatch_mask = (sid_present & ~tag_present) | (~sid_present & tag_present)
    return df.loc[mismatch_mask, ["Document", "State ID Number", "PII - Personal Info"]]


def check_combo_tag_mismatch(df):
    required = ["Date of Birth", "Social Security Number (SSN)", "PII - Personal Info"]
    if not all(col in df for col in required):
        return pd.DataFrame()
    dob_present = df["Date of Birth"].fillna("").str.strip() != ""
    ssn_present = df["Social Security Number (SSN)"].fillna("").str.strip() != ""
    ssn_tag = df["PII - Personal Info"].str.contains(r";?Full Social Security Number;?", na=False, regex=True)
    dob_tag = df["PII - Personal Info"].str.contains(r";?Date of Birth;?", na=False, regex=True)
    tag_present = ssn_tag & dob_tag
    mismatch_mask = ((dob_present & ssn_present) & ~tag_present) | (~dob_present & ~ssn_present & tag_present)
    return df.loc[mismatch_mask, required + ["Document"] if "Document" not in required else required]


def run_all_tag_logic_checks(df, output_file):
    checks = {
        "Minor_DOB_Mismatch": check_minor_dob_mismatch,
        "SSN_Tag_Mismatch": check_ssn_tag_mismatch,
        "DOB_Tag_Mismatch": check_dob_tag_mismatch,
        "DriverLicense_Tag_Mismatch": check_driverlicense_tag_mismatch,
        "ITIN_Tag_Mismatch": check_itin_tag_mismatch,
        "StateId_Tag_Mismatch": check_stateid_tag_mismatch,
        "DOB_SSN_Combo_Tag_Mismatch": check_combo_tag_mismatch,
    }
    summary = []
    for name, func in checks.items():
        try:
            result = func(df)
            if not result.empty:
                save_result(output_file, name, result)
            summary.append((name, len(result)))
        except Exception as e:
            summary.append((name, f"Error: {e}"))
    return summary


CLEANUP_CHECKS = {
    "Invalid_Zip": invalid_zip, "Invalid_SSN": invalid_ssn, "SSN_StartsWith9": ssn_starts_with_9,
    "Invalid_DOB": invalid_dob, "Invalid_Phone": invalid_phone, "Invalid_Address": invalid_address,
    "Reverse_Name_Pairs": reverse_name_pairs, "Same_First_Last_Name": same_or_similar_names,
    "Similar_First_Name": find_similar_first_names, "Similar_Last_Name": find_similar_last_names,
}
TAG_LOGIC_CHECKS = {
    "Minor_DOB_Mismatch": check_minor_dob_mismatch, "SSN_Tag_Mismatch": check_ssn_tag_mismatch,
    "DOB_Tag_Mismatch": check_dob_tag_mismatch, "DriverLicense_Tag_Mismatch": check_driverlicense_tag_mismatch,
    "ITIN_Tag_Mismatch": check_itin_tag_mismatch, "StateId_Tag_Mismatch": check_stateid_tag_mismatch,
    "DOB_SSN_Combo_Tag_Mismatch": check_combo_tag_mismatch,
}


def load_input(input_path, sheet_name=None):
    if input_path.lower().endswith(".csv"):
        try:
            return pd.read_csv(input_path, dtype=str, encoding="utf-8")
        except UnicodeDecodeError:
            return pd.read_csv(input_path, dtype=str, encoding="ISO-8859-1")
    df = pd.read_excel(input_path, sheet_name=sheet_name or 0, dtype=str)
    return df.where(pd.notna(df), None)


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Path to the cleaned Excel/CSV file to QC")
    parser.add_argument("--output", required=True, help="Path to write the QC report workbook")
    parser.add_argument("--sheet", help="Sheet name to read (Excel input only; defaults to the first sheet)")
    parser.add_argument("--all", action="store_true", help="Run all consistency + cleanup + tag-logic checks")
    parser.add_argument("--consistency", action="store_true", help="Run all CHECK_MAP consistency checks")
    parser.add_argument("--cleanup", action="store_true", help="Run all format/fuzzy-match cleanup checks")
    parser.add_argument("--tag-logic", action="store_true", help="Run all PII-tag consistency checks")
    parser.add_argument("--check", help="Run a single named check (see CHECK_MAP keys or CLEANUP_CHECKS/TAG_LOGIC_CHECKS)")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if not os.path.exists(args.input):
        sys.exit(f"Input file not found: {args.input}")
    if not any([args.all, args.consistency, args.cleanup, args.tag_logic, args.check]):
        sys.exit("Nothing to do — pass --all, --consistency, --cleanup, --tag-logic, or --check NAME.")

    if os.path.exists(args.output):
        os.remove(args.output)

    df = load_input(args.input, args.sheet)
    all_summary = []

    if args.all or args.consistency:
        print("\nRunning consistency checks...")
        all_summary += run_all_consistency_checks(df, args.output)

    if args.all or args.cleanup:
        print("\nRunning format/fuzzy-match cleanup checks...")
        all_summary += run_all_cleanup_checks(df, args.output)

    if args.all or args.tag_logic:
        print("\nRunning tag-logic checks...")
        all_summary += run_all_tag_logic_checks(df, args.output)

    if args.check:
        name = args.check
        if name in CHECK_MAP:
            col1, col2, ctype = CHECK_MAP[name]
            result = run_check(df, col1, col2, ctype)
        elif name in CLEANUP_CHECKS:
            result = CLEANUP_CHECKS[name](df)
        elif name in TAG_LOGIC_CHECKS:
            result = TAG_LOGIC_CHECKS[name](df)
        else:
            sys.exit(f"Unknown check name: {name}")
        if not result.empty:
            save_result(args.output, name, result)
        all_summary.append((name, len(result)))

    print_summary(all_summary)
    print(f"\nReport saved to: {args.output}")
