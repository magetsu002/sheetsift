# SheetSift

SheetSift extracts, validates, normalizes, deduplicates, and audits contact records from inconsistent Excel workbooks.

It is designed for real-world datasets where files may contain different sheet layouts, inconsistent headers, duplicate records, malformed values, and unrelated columns.

## Why SheetSift?

Combining spreadsheets is easy when every file has the same structure. Real business data usually does not.

SheetSift avoids unsafe assumptions:

- names and phone numbers must come from the same row
- worksheets without trustworthy column mappings are skipped
- uncertain records are separated for review
- duplicate files are detected before processing
- duplicate contacts are merged by normalized phone number
- every accepted record keeps source information for auditing
- interrupted runs can resume from saved progress

## Supported input

- `.xlsx`
- `.xlsm`
- `.xls`
- ZIP archives containing supported spreadsheet files
- directories containing supported spreadsheet files

## Current phone validation profile

The current profile accepts mobile numbers using these national prefixes:

```text
050
052
054
055
056
058
````

Accepted numbers are normalized and stored as text in this format:

```text
00971500000000
```

Storing phone numbers as text preserves the leading zeroes in spreadsheet applications.

## Outputs

Running the extractor creates:

| File                  | Purpose                                                                                           |
| --------------------- | ------------------------------------------------------------------------------------------------- |
| `contacts_clean.csv`  | Deduplicated names and normalized phone numbers                                                   |
| `contacts_audit.csv`  | Accepted contacts with source file, sheet, row, original values, confidence, and occurrence count |
| `contacts_review.csv` | Potential records that failed strict acceptance                                                   |
| `file_report.csv`     | Processing result for every file                                                                  |
| `sheet_report.csv`    | Detected mappings and skipped-sheet explanations                                                  |
| `summary.json`        | Final extraction totals                                                                           |
| `progress.sqlite3`    | Resumable processing state                                                                        |

CSV output is deliberate because it can scale beyond Excel's limit of 1,048,576 rows per worksheet.

The optional strict exporter creates a formatted `.xlsx` workbook with:

* `Clean Contacts`
* `Rejected Names`
* `Summary`

## Installation

SheetSift requires Python 3.11 or newer.

```bash
git clone https://github.com/magetsu002/sheetsift.git
cd sheetsift

python -m venv .venv
source .venv/bin/activate

pip install -r requirements.txt
```

On Windows PowerShell:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Quick start

Process a ZIP archive:

```bash
python extract_contacts.py /path/to/workbooks.zip \
  --output ./results \
  --reset \
  --verbose
```

Process a directory:

```bash
python extract_contacts.py /path/to/workbooks \
  --output ./results \
  --reset \
  --verbose
```

## Test before a full run

A small test is strongly recommended before processing a large archive:

```bash
python extract_contacts.py /path/to/workbooks.zip \
  --output ./test-results \
  --reset \
  --limit 5 \
  --verbose
```

Inspect these files:

```text
test-results/contacts_clean.csv
test-results/contacts_audit.csv
test-results/contacts_review.csv
test-results/sheet_report.csv
```

Then run the complete dataset without `--limit`.

## Resume an interrupted run

SheetSift stores progress in SQLite.

Run the same command again without `--reset`:

```bash
python extract_contacts.py /path/to/workbooks.zip \
  --output ./results \
  --verbose
```

Using `--reset` deletes the previous processing state and starts over.

## Create a strict Excel workbook

After extraction finishes:

```bash
python strict_export.py \
  --database ./results/progress.sqlite3 \
  --output ./results/contacts_clean_strict.xlsx
```

The phone column is explicitly stored as text so values keep their leading `00`.

## Manual mappings

SheetSift skips sheets it cannot map confidently instead of guessing.

Create a configuration file when a workbook uses unusual headers or layouts:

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

Pass it to the extractor:

```bash
python extract_contacts.py /path/to/workbooks.zip \
  --output ./results \
  --config ./config.json \
  --reset \
  --verbose
```

Column indexes are one-based:

```text
A = 1
B = 2
C = 3
```

For split names:

```json
{
  "header_row": 1,
  "first_name_columns": [1],
  "last_name_columns": [2],
  "phone_columns": [4]
}
```

## Recommended workflow

1. Run a five-file test.
2. Review `contacts_audit.csv` and `sheet_report.csv`.
3. Add manual mappings only for sheets you recognize.
4. Run the complete archive.
5. Generate the strict Excel workbook.
6. Keep the audit and report files for traceability.

## Privacy

All example names and phone numbers in this repository are synthetic.

Do not commit:

* real contact data
* source spreadsheets
* generated exports
* SQLite databases
* ZIP archives
* logs
* credentials
* company-specific configuration

## Limitations

SheetSift is intentionally conservative.

It may skip valid records when:

* headers are missing
* columns are ambiguous
* names and phone numbers are not on the same row
* merged cells distort the worksheet structure
* a sheet requires manual mapping
* the current phone validation profile does not match the dataset

This is preferable to silently producing incorrect contacts.

## License

No license has been added yet. Until one is included, standard copyright restrictions apply.
