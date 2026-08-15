# PII Breach-Data Cleanup & QC Toolkit

A five-stage toolkit for cleaning, standardizing, and quality-checking
US data-breach notification datasets — the kind of large, messy Excel/CSV
exports that need to be normalized, validated, and cross-checked before
they can be used to generate notification letters or compliance reports.

Built out of real work processing large-scale breach data exports
(SSNs, DOBs, addresses, driver's license numbers, passport numbers, and
other PII/PHI identifiers) and rewritten here as a clean, general-purpose,
config-free toolkit with synthetic sample data so it runs out of the box.

## The pipeline

```
raw export (CSV/XLS/XLSX)
        │
        ▼
 csv_to_xlsx.py / batch_csv_to_xlsx.py   (format conversion, encoding detection)
        │
        ▼
 name_splitter.py                        (optional: split a combined "Full Name" column)
        │
        ▼
 pii_normalizer.py                       (standardize names/address/SSN/ZIP/state/DOB, tag PII)
        │
        ▼
 qc_checks.py                            (consistency + fuzzy-match + tag-logic QC report)
        │
        ▼
 build_dashboard.py                      (add a navigable Dashboard sheet to the report)
```

Each stage is independently runnable — use the ones you need, in any order
that fits your data.

## Scripts

| Script | Purpose |
|---|---|
| `src/csv_to_xlsx.py` | Convert a single CSV/XLS file to XLSX. |
| `src/batch_csv_to_xlsx.py` | Batch-convert CSVs to XLSX with automatic encoding detection and explicit leading-zero preservation (for ZIPs, SSNs, ID numbers). |
| `src/name_splitter.py` | Split a single "Full Name" field into First/Middle/Last/Suffix, handling comma vs. natural order, multi-word last-name prefixes (van, von, de la...), Gaelic O' prefixes, and suffixes/titles anywhere in the string. |
| `src/pii_normalizer.py` | Standardize first/last names, addresses (with USPS-style abbreviations), SSNs (with real SSA validity rules — see below), ZIP codes, states, and dates of birth. Produces a `PII - Personal Info` tag column. |
| `src/qc_checks.py` | Runs three families of QC checks (see below) and writes each as its own sheet in a report workbook. |
| `src/build_dashboard.py` | Adds a hyperlinked "Dashboard" sheet to a multi-sheet workbook so reviewers can navigate a large QC report quickly. |
| `sample_data/generate_sample_data.py` | Generates a small synthetic dataset (including deliberately duplicate/reversed/typo'd/invalid records) so every script above can be run immediately. |

## What `qc_checks.py` actually checks

1. **Consistency checks** — configurable "one X, many Y" relationship checks (e.g. one SSN linked to multiple names, one name linked to multiple addresses). The full set of checks is a plain dictionary (`CHECK_MAP`) at the top of the file — add or remove checks without touching any logic.
2. **Format & fuzzy-match cleanup checks** — invalid ZIP/SSN/DOB/phone/address formatting, reversed name pairs ("John Doe" vs "Doe John") found via an efficient set-intersection (no full self-join), and Soundex + prefix fuzzy matching to surface likely-duplicate names (e.g. "Jon Smith" vs "John Smith"), with a Disjoint Set Union (union-find) to correctly cluster matches that are only related transitively.
3. **Tag-logic checks** — cross-checks that the `PII - Personal Info` tag column actually agrees with which PII fields are populated on each row (e.g. an SSN is present but not tagged, or a birthdate implying a minor isn't flagged `Is Minor`).

## SSN validation rules (in `pii_normalizer.py`)

Not just formatting — real SSA validity rules:
- Numbers starting with **9** are reclassified as ITINs, not SSNs.
- Numbers starting with **666** or **000**, with a **00** middle group, or a **0000** last group are treated as invalid placeholders and dropped.

## Setup

```bash
git clone https://github.com/<your-username>/pii-breach-data-toolkit.git
cd pii-breach-data-toolkit
python3 -m venv .venv && source .venv/bin/activate  # optional but recommended
pip install -r requirements.txt
```

## Quick start (using generated sample data)

```bash
# 1. Generate a synthetic sample dataset
python3 sample_data/generate_sample_data.py --output-dir ./sample_data

# 2. Normalize PII fields
python3 src/pii_normalizer.py \
  --input ./sample_data/raw_breach_data.xlsx \
  --output ./output/cleaned.xlsx \
  --first-name-col "First Name" --last-name-col "Last Name" \
  --address-col "Street Address" --ssn-col "Social Security Number (SSN)" \
  --zip-col "Zip Code" --state-col "State" --dob-col "Date of Birth"

# 3. Split a combined full-name column (separate example dataset)
python3 src/name_splitter.py \
  --input ./sample_data/full_names.xlsx \
  --output ./output/names_split.xlsx \
  --full-name-col "Full Name"

# 4. qc_checks.py expects canonical column names (Full Name, First Name,
#    Last Name, Social Security Number (SSN), Date of Birth, Street Address).
#    pii_normalizer.py's output uses correctedFirstName / correctedSSN / etc.,
#    so map those onto the canonical names before running QC:
python3 -c "
import pandas as pd
df = pd.read_excel('./output/cleaned.xlsx')
df['Full Name'] = df['correctedFirstName'].fillna('') + ' ' + df['correctedLastName'].fillna('')
df['First Name'] = df['correctedFirstName']
df['Last Name'] = df['correctedLastName']
df['Social Security Number (SSN)'] = df['correctedSSN']
df['Date of Birth'] = df['correctedDOB']
df['Street Address'] = df['correctedAddress']
df.to_excel('./output/qc_ready.xlsx', index=False)
"

# 5. Run the full QC suite on the cleaned, canonically-named data
python3 src/qc_checks.py \
  --input ./output/qc_ready.xlsx \
  --output ./output/qc_report.xlsx \
  --all

# 6. Add a navigable dashboard sheet to the report
python3 src/build_dashboard.py --input ./output/qc_report.xlsx

# Convert a folder of raw CSVs to XLSX
python3 src/batch_csv_to_xlsx.py --input-dir ./sample_data/raw_csvs
```

## Design notes

- **No hardcoded paths or client data.** All scripts take input/output
  locations as CLI arguments. (An earlier draft of the QC logic was
  built against a specific real breach case and hardcoded to that
  client's file layout — it's not included here; `qc_checks.py` is the
  generalized, config-driven rewrite of that same logic.)
- **Deduplicated on purpose.** The QC-check logic went through several
  rounds of iteration with functions redefined 2-3 times in the same
  file (only the last definition of each ever actually ran — earlier
  ones were dead code). Before writing `qc_checks.py`, I verified
  programmatically (via `inspect.getsource` on the imported module)
  exactly which version of each function was live, rather than
  guessing from reading the file top to bottom.
- **Everything read as text (`dtype=str`).** Breach data is treated as
  text throughout, so pandas never silently reinterprets SSNs, ZIP
  codes, or ID numbers as numbers and drops leading zeros.
- **Failure isolation.** Each individual check/conversion is wrapped so
  one bad file, missing column, or malformed row doesn't abort an
  entire batch run.

## Supported input formats

`.csv`, `.xls`, `.xlsx`

## License

MIT — see [LICENSE](LICENSE).
