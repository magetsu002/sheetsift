# Strict UAE Contact Extractor

This tool extracts **only trustworthy same-row name and UAE mobile pairs** from `.xlsx`, `.xlsm`, and `.xls` files.

## What it fixes

The extractor does **not** guess that nearby text is a person's name. A worksheet is processed only when it has:

- a detected or manually configured name column; and
- a detected or manually configured phone column.

Accepted UAE mobiles are normalized to this exact text format:

```text
00971500000000
```

Accepted national prefixes: `050`, `052`, `054`, `055`, `056`, and `058`.

## Outputs

- `contacts_clean.csv` — only `Name, Phone Number`; unique by normalized phone.
- `contacts_audit.csv` — clean contacts plus source file, sheet, row, original values, confidence, and occurrence count.
- `contacts_review.csv` — rows with a valid-looking name or phone that failed strict acceptance.
- `file_report.csv` — processed, duplicate, skipped, and failed files.
- `sheet_report.csv` — detected column mappings and skipped sheets.
- `summary.json` — final totals.
- `progress.sqlite3` — resumable extraction state.

CSV is deliberate: it handles millions of contacts without Excel's 1,048,576-row-per-sheet limit. Excel opens UTF-8 CSV files normally.

## Install

```bash
cd uae_contact_extractor
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Run against your ZIP

```bash
python extract_contacts.py /path/to/data.zip \
  --output ./results \
  --reset
```

Test the first five files before the full run:

```bash
python extract_contacts.py /path/to/data.zip \
  --output ./test-results \
  --reset \
  --limit 5 \
  --verbose
```

A stopped run can be resumed by running the same command again **without** `--reset`.

## Manual mapping for unusual sheets

Sheets without trustworthy headers are skipped instead of guessed. Add their exact file path and sheet name to `config.json`:

```json
{
  "files": {
    "Folder/example.xlsx": {
      "sheets": {
        "Sheet1": {
          "header_row": 3,
          "name_columns": [2],
          "phone_columns": [5]
        }
      }
    }
  }
}
```

Column numbers are one-based: `A=1`, `B=2`, and so on.

For split names:

```json
{
  "header_row": 1,
  "first_name_columns": [1],
  "last_name_columns": [2],
  "phone_columns": [4]
}
```

## Recommended quality workflow

1. Run a five-file test.
2. Inspect `contacts_audit.csv` and `sheet_report.csv`.
3. Add manual mappings only for sheets you recognize.
4. Run the full archive.
5. Keep `contacts_clean.csv` as the import list and retain the audit/report files for traceability.


## Privacy

All example names and phone numbers in this repository are synthetic. Do not commit real contact data, databases, source spreadsheets, or generated exports.
