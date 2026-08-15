#!/usr/bin/env python3
"""
name_splitter.py

Splits a single "Full Name" column into First Name / Middle Initial /
Last Name / Suffix, handling the messy real-world cases that trip up naive
`.split()` approaches:

  - Comma format ("Smith, John A") vs. natural order ("John A Smith")
  - Middle initials vs. genuine one-word first/last names
  - Multi-token last-name prefixes (van, von, de la, du, ...)
  - Gaelic "O'" prefixes ("O'Brien" vs. a genuine middle initial "O")
  - Suffixes and titles appearing anywhere in the string (Jr, III, PhD, Dr, ...)
  - Mc/Mac surname capitalization ("mcewen" -> "McEwen")

Complements pii_normalizer.py, which instead standardizes *already split*
First Name / Last Name columns. Use this one when your source data has a
single combined name field that needs splitting first.

Example:
    python name_splitter.py \
        --input ./sample_data/raw_breach_data.xlsx \
        --output ./output/names_split.xlsx \
        --full-name-col "Full Name"
"""

import argparse
import os
import re
import sys

import pandas as pd

LAST_PREFIXES = {
    "de", "de la", "del",
    "van", "van de", "van der",
    "von",
    "le", "la",
    "du", "di", "da",
    "st", "st.",
    "o",  # only used when we detect a genuine O' prefix in the original name
}

SUFFIX_MAP = {
    "jr": "Jr", "sr": "Sr",
    "i": "I", "ii": "II", "iii": "III",
    "iv": "IV", "v": "V", "vi": "VI",
    "vii": "VII", "viii": "VIII", "ix": "IX",
    "x": "X", "xi": "XI",
    "1st": "I", "2nd": "II", "3rd": "III", "4th": "IV",
}

TITLE_PATTERN = r"\b(dr|mr|ms|mrs|phd|md|esq)\b"


def normalize_fullname(raw):
    """Strip punctuation/titles from a raw full-name string; detect a Gaelic O' prefix."""
    if raw is None or pd.isna(raw):
        return "", False

    raw_str = str(raw).strip()
    o_prefix_detected = bool(re.search(r"\bO[.\u2019'_]", raw_str, flags=re.IGNORECASE))

    mod = re.sub(r"[.\u2019']", " ", raw_str)
    mod = re.sub(TITLE_PATTERN, "", mod, flags=re.IGNORECASE)
    mod = " ".join(mod.split())

    return mod, o_prefix_detected


def extract_suffixes(tokens):
    """Pull out any suffix tokens (Jr, III, ...) found anywhere in the token list."""
    suffixes = []
    remaining = []
    for t in tokens:
        low = t.lower()
        if low in SUFFIX_MAP:
            suffixes.append(SUFFIX_MAP[low])
        else:
            remaining.append(t)
    return remaining, " ".join(suffixes)


def proper_case(text):
    """Title-case each word (respecting hyphenated parts) and apply Mc/Mac capitalization."""
    if not text:
        return ""

    def cap_h(part):
        return "-".join(p.capitalize() for p in part.split("-"))

    text = " ".join(cap_h(w) for w in text.split())
    text = re.sub(r"\b(Mc|Mac)([a-z])", lambda m: m.group(1) + m.group(2).upper(), text)
    return text


def final_clean(v, allow_hyph=False):
    """Strip remaining special characters; optionally keep hyphens (for last names)."""
    if v is None:
        return ""
    v = str(v)
    v = re.sub(r"[^\w\s-]", " ", v) if allow_hyph else re.sub(r"[^\w\s]", " ", v)
    return " ".join(v.split())


def split_comma_name(name, o_prefix_detected):
    """Split a "Last, First Middle" formatted name."""
    last_part, first_part = [p.strip() for p in name.split(",", 1)]

    last_tokens = last_part.split()
    last_tokens, s1 = extract_suffixes(last_tokens)

    if last_tokens and last_tokens[0].lower() in SUFFIX_MAP:
        s1 = (s1 + " " + SUFFIX_MAP[last_tokens[0].lower()]).strip()
        last_tokens = last_tokens[1:]

    last_name = " ".join(last_tokens)

    first_tokens = first_part.split()
    first_tokens, s2 = extract_suffixes(first_tokens)
    suffix = " ".join(x for x in [s1, s2] if x).strip()

    if len(first_tokens) >= 3 and len(first_tokens[-1]) == 1 and first_tokens[-1].isalpha():
        middle = first_tokens[-1]
        first = " ".join(first_tokens[:-1])
        return first, middle, last_name, suffix

    if len(first_tokens) >= 2 and len(first_tokens[1]) == 1:
        return first_tokens[0], first_tokens[1], last_name, suffix

    return " ".join(first_tokens), "", last_name, suffix


def split_no_comma(name, o_prefix_detected):
    """Split a natural-order "First Middle Last" formatted name."""
    tokens = name.split()
    tokens, suffix = extract_suffixes(tokens)

    if not tokens:
        return "", "", "Unknown", suffix

    if len(tokens) == 1:
        return "", "", "Unknown", suffix

    if len(tokens) == 2:
        return tokens[0], "", tokens[1], suffix

    if len(tokens) == 3:
        t1, t2, t3 = tokens

        if t2.lower() == "o" and o_prefix_detected:
            return t1, "", f"O {t3}", suffix

        if len(t2) == 1 and t2.isalpha() and not o_prefix_detected:
            return t1, t2, t3, suffix

        if t2.lower() in LAST_PREFIXES:
            return t1, "", f"{t2} {t3}", suffix

        return f"{t1} {t2}", "", t3, suffix

    # 4+ tokens
    t1, t2, t3, *rest = tokens

    if len(t3) == 1 and t3.isalpha():
        return f"{t1} {t2}", t3, " ".join(rest), suffix

    if t2.lower() == "o" and o_prefix_detected:
        return t1, "", " ".join(tokens[1:]), suffix

    if t2.lower() in LAST_PREFIXES:
        return t1, "", " ".join(tokens[1:]), suffix

    return f"{t1} {t2}", "", " ".join(tokens[2:]), suffix


def split_name(full):
    """Master dispatcher: normalize, then route to comma or no-comma splitting logic."""
    name, o_prefix = normalize_fullname(full)
    if name == "":
        return "", "", "Unknown", ""
    if "," in name:
        return split_comma_name(name, o_prefix)
    return split_no_comma(name, o_prefix)


def process_file(input_path, output_path, full_name_col):
    df = pd.read_csv(input_path) if input_path.lower().endswith("csv") else pd.read_excel(input_path)

    if full_name_col not in df.columns:
        sys.exit(f"Column '{full_name_col}' not found. Available columns: {list(df.columns)}")

    result = df[full_name_col].apply(lambda x: pd.Series(split_name(x)))
    result.columns = ["First Name", "Middle Initial", "Last Name", "Suffix"]

    idx = df.columns.get_loc(full_name_col)
    for i, c in enumerate(result.columns):
        df.insert(idx + i + 1, c, result[c])

    for c in ["First Name", "Middle Initial", "Last Name", "Suffix"]:
        allow_h = c == "Last Name"
        df[c] = df[c].apply(lambda v: final_clean(v, allow_h))
        df[c] = df[c].apply(proper_case)

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    df.to_excel(output_path, index=False)
    print(f"Done. Saved to: {output_path}")


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Path to source .csv/.xlsx file")
    parser.add_argument("--output", required=True, help="Path to write the output .xlsx file")
    parser.add_argument("--full-name-col", required=True, help="Column name containing the full name to split")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if not os.path.exists(args.input):
        sys.exit(f"Input file not found: {args.input}")
    process_file(args.input, args.output, args.full_name_col)
