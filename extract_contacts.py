#!/usr/bin/env python3
"""Strict, auditable UAE contact extractor.

Design principles:
- Only extracts name and phone values from explicitly detected/mapped columns.
- Never pairs a phone with arbitrary nearby text.
- Only accepts UAE mobile numbers and normalizes to 009715XXXXXXXX.
- Deduplicates source files by SHA-256 and contacts by normalized phone.
- Keeps source provenance and rejected/uncertain rows for review.
- Streams through large workbooks and stores progress in SQLite.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import logging
import re
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Iterator, Sequence

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.cell.cell import MergedCell
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Missing dependency: openpyxl. Run: pip install -r requirements.txt") from exc

ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
SPACE_RE = re.compile(r"\s+")
NON_WORD_RE = re.compile(r"[^a-z0-9\u0600-\u06ff]+", re.I)
EMAIL_RE = re.compile(r"[^\s@]+@[^\s@]+\.[^\s@]+")
URL_RE = re.compile(r"(?:https?://|www\.)\S+", re.I)
PHONE_TOKEN_RE = re.compile(r"(?<!\d)(?:\+?971|00971|0)?[\s()./-]*5(?:[\s()./-]*\d){8}(?!\d)")

# UAE mobile prefixes in national form.
ALLOWED_PREFIXES = {"50", "52", "54", "55", "56", "58"}

NAME_HEADERS = {
    "name", "full name", "fullname", "customer name", "client name", "contact name",
    "lead name", "owner name", "buyer name", "seller name", "tenant name", "investor name",
    "اسم", "الاسم", "الإسم", "اسم العميل", "اسم الزبون", "اسم المالك", "اسم الشخص",
    "اسم المستثمر", "اسم المتعامل", "اسم جهة الاتصال",
}
FIRST_NAME_HEADERS = {
    "first name", "firstname", "given name", "forename", "الاسم الأول", "الاسم الاول",
}
LAST_NAME_HEADERS = {
    "last name", "lastname", "surname", "family name", "اللقب", "اسم العائلة", "اسم العائله",
}
PHONE_HEADERS = {
    "phone", "phone no", "phone number", "mobile", "mobile no", "mobile number",
    "telephone", "tel", "cell", "cell phone", "contact no", "contact number", "whatsapp",
    "whats app", "gsm", "primary phone", "secondary phone", "رقم الهاتف", "رقم الجوال",
    "رقم الموبايل", "الهاتف", "هاتف", "الجوال", "جوال", "موبايل", "تليفون", "تلفون",
    "واتساب", "رقم التواصل",
}

BAD_NAME_EXACT = {
    "name", "full name", "customer", "client", "owner", "lead", "phone", "mobile",
    "telephone", "number", "contact", "whatsapp", "اسم", "الاسم", "الإسم", "رقم",
    "unknown", "n a", "na", "none", "null", "test", "false", "true",
}
BAD_NAME_TERMS = {
    "address", "street", "road", "tower", "building", "apartment", "villa", "plot", "unit",
    "floor", "project", "community", "property", "email", "salary", "amount", "price", "status",
    "العنوان", "الشارع", "المبنى", "البرج", "الشقة", "الفيلا", "المشروع", "العقار", "السعر",
}


@dataclass(frozen=True)
class ColumnMap:
    header_row: int
    name_cols: tuple[int, ...]
    first_cols: tuple[int, ...]
    last_cols: tuple[int, ...]
    phone_cols: tuple[int, ...]
    confidence: int
    source: str


@dataclass(frozen=True)
class ContactCandidate:
    name: str
    phone: str
    source_file: str
    source_sheet: str
    source_row: int
    raw_name: str
    raw_phone: str
    confidence: int


def clean_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).replace("\x00", " ").translate(ARABIC_DIGITS).strip()
    return SPACE_RE.sub(" ", text)


def normalize_header(value: object) -> str:
    text = clean_text(value).lower()
    text = NON_WORD_RE.sub(" ", text)
    return SPACE_RE.sub(" ", text).strip()


def header_type(value: object) -> str | None:
    header = normalize_header(value)
    if not header:
        return None
    if header in FIRST_NAME_HEADERS:
        return "first"
    if header in LAST_NAME_HEADERS:
        return "last"
    if header in PHONE_HEADERS:
        return "phone"
    if header in NAME_HEADERS:
        return "name"
    # Conservative fuzzy header matching only. Avoid generic "number" and "contact".
    if any(token in header for token in ("phone number", "mobile number", "telephone number", "رقم الهاتف", "رقم الجوال", "رقم الموبايل")):
        return "phone"
    if header.endswith(" name") and not any(term in header for term in ("company", "project", "building", "property", "community")):
        return "name"
    if header.startswith("اسم ") and not any(term in header for term in ("الشركة", "المشروع", "المبنى", "العقار")):
        return "name"
    return None


def normalize_uae_mobile(value: object) -> str | None:
    """Normalize a single UAE mobile to 009715XXXXXXXX, otherwise return None."""
    text = clean_text(value)
    if not text:
        return None

    # Reject cells containing letters unless the only text is formatting labels like "tel".
    stripped = re.sub(r"(?i)\b(?:tel|phone|mobile|whatsapp|gsm)\b", "", text)
    if re.search(r"[A-Za-z\u0600-\u06ff]", stripped):
        return None

    digits = re.sub(r"\D", "", text)
    if digits.startswith("00971"):
        national = digits[5:]
    elif digits.startswith("971"):
        national = digits[3:]
    elif digits.startswith("0"):
        national = digits[1:]
    else:
        national = digits

    # Some exports include +971 followed by an extra domestic zero.
    if national.startswith("0") and len(national) == 10:
        national = national[1:]

    if len(national) != 9 or not national.startswith("5"):
        return None
    if national[:2] not in ALLOWED_PREFIXES:
        return None
    return "00971" + national


def extract_phone_values(value: object) -> list[tuple[str, str]]:
    """Return [(normalized, raw_fragment)] from a phone-column cell only."""
    text = clean_text(value)
    if not text:
        return []

    candidates = [text]
    candidates.extend(part.strip() for part in re.split(r"[;,|\n]+", text) if part.strip())
    candidates.extend(match.group(0) for match in PHONE_TOKEN_RE.finditer(text))

    output: list[tuple[str, str]] = []
    seen: set[str] = set()
    for candidate in candidates:
        phone = normalize_uae_mobile(candidate)
        if phone and phone not in seen:
            output.append((phone, candidate))
            seen.add(phone)
    return output


def clean_name(value: object) -> str:
    text = clean_text(value)
    if not text:
        return ""
    text = EMAIL_RE.sub(" ", text)
    text = URL_RE.sub(" ", text)
    text = PHONE_TOKEN_RE.sub(" ", text)
    text = SPACE_RE.sub(" ", text).strip(" ,;:|/\\._-")
    if not 2 <= len(text) <= 100:
        return ""
    normalized = normalize_header(text)
    if normalized in BAD_NAME_EXACT:
        return ""
    if any(term in normalized for term in BAD_NAME_TERMS):
        return ""
    letters = sum(char.isalpha() for char in text)
    digits = sum(char.isdigit() for char in text)
    if letters < 2 or digits > 2:
        return ""
    if "@" in text or text.startswith(("{", "[", "#")):
        return ""
    return text


def detect_columns(rows: Sequence[Sequence[object]], scan_rows: int = 30) -> ColumnMap | None:
    """Detect a header row. Requires at least one phone and one name field."""
    best: ColumnMap | None = None
    for row_index, row in enumerate(rows[:scan_rows], start=1):
        kinds: dict[str, list[int]] = {"name": [], "first": [], "last": [], "phone": []}
        nonempty = 0
        for col_index, value in enumerate(row, start=1):
            if clean_text(value):
                nonempty += 1
            kind = header_type(value)
            if kind:
                kinds[kind].append(col_index)
        has_name = bool(kinds["name"] or kinds["first"] or kinds["last"])
        if not kinds["phone"] or not has_name:
            continue
        confidence = 70 + min(15, 5 * len(kinds["phone"])) + min(10, 5 * (len(kinds["name"]) + len(kinds["first"]) + len(kinds["last"])))
        if nonempty <= 2:
            confidence -= 5
        mapping = ColumnMap(
            header_row=row_index,
            name_cols=tuple(kinds["name"]),
            first_cols=tuple(kinds["first"]),
            last_cols=tuple(kinds["last"]),
            phone_cols=tuple(kinds["phone"]),
            confidence=min(confidence, 100),
            source="detected",
        )
        if best is None or mapping.confidence > best.confidence:
            best = mapping
    return best


def combine_name(row: Sequence[object], mapping: ColumnMap) -> tuple[str, str]:
    def at(column: int) -> object:
        return row[column - 1] if column - 1 < len(row) else None

    explicit_names = [(clean_name(at(col)), clean_text(at(col))) for col in mapping.name_cols]
    explicit_names = [(clean, raw) for clean, raw in explicit_names if clean]
    if explicit_names:
        return max(explicit_names, key=lambda pair: len(pair[0]))

    first = [clean_name(at(col)) for col in mapping.first_cols]
    last = [clean_name(at(col)) for col in mapping.last_cols]
    parts = [part for part in (*first, *last) if part]
    combined = clean_name(" ".join(parts))
    return combined, " | ".join(clean_text(at(col)) for col in (*mapping.first_cols, *mapping.last_cols) if clean_text(at(col)))


def parse_manual_mapping(config: dict, relative_file: str, sheet_name: str) -> ColumnMap | None:
    files = config.get("files", {})
    rule = files.get(relative_file, {}).get("sheets", {}).get(sheet_name)
    if not rule:
        return None
    return ColumnMap(
        header_row=int(rule["header_row"]),
        name_cols=tuple(int(x) for x in rule.get("name_columns", [])),
        first_cols=tuple(int(x) for x in rule.get("first_name_columns", [])),
        last_cols=tuple(int(x) for x in rule.get("last_name_columns", [])),
        phone_cols=tuple(int(x) for x in rule.get("phone_columns", [])),
        confidence=100,
        source="manual",
    )


def iter_xlsx(path: Path) -> Iterator[tuple[str, Iterator[tuple[int, tuple[object, ...]]], list[tuple[object, ...]]]]:
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for worksheet in workbook.worksheets:
            iterator = worksheet.iter_rows(values_only=True)
            preview: list[tuple[object, ...]] = []
            for _ in range(30):
                try:
                    preview.append(tuple(next(iterator)))
                except StopIteration:
                    break

            def full_rows(preview_rows=preview, rest=iterator):
                for index, row in enumerate(preview_rows, start=1):
                    yield index, row
                for index, row in enumerate(rest, start=len(preview_rows) + 1):
                    yield index, tuple(row)

            yield worksheet.title, full_rows(), preview
    finally:
        workbook.close()


def iter_xls(path: Path):
    try:
        import xlrd
    except ImportError as exc:
        raise RuntimeError("Legacy .xls support requires xlrd==2.0.1") from exc
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        for worksheet in workbook.sheets():
            preview = [tuple(worksheet.row_values(i)) for i in range(min(30, worksheet.nrows))]

            def full_rows(sheet=worksheet):
                for index in range(sheet.nrows):
                    yield index + 1, tuple(sheet.row_values(index))

            yield worksheet.name, full_rows(), preview
    finally:
        workbook.release_resources()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def initialize_db(path: Path) -> sqlite3.Connection:
    connection = sqlite3.connect(path)
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute("PRAGMA synchronous=NORMAL")
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS files (
            path TEXT PRIMARY KEY, sha256 TEXT, status TEXT, sheets INTEGER DEFAULT 0,
            rows_scanned INTEGER DEFAULT 0, accepted INTEGER DEFAULT 0, rejected INTEGER DEFAULT 0,
            note TEXT DEFAULT ''
        );
        CREATE UNIQUE INDEX IF NOT EXISTS files_sha_success ON files(sha256) WHERE status='processed';
        CREATE TABLE IF NOT EXISTS contacts (
            phone TEXT PRIMARY KEY, name TEXT NOT NULL, source_file TEXT NOT NULL,
            source_sheet TEXT NOT NULL, source_row INTEGER NOT NULL,
            raw_name TEXT, raw_phone TEXT, confidence INTEGER NOT NULL,
            occurrences INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS review (
            id INTEGER PRIMARY KEY AUTOINCREMENT, reason TEXT NOT NULL,
            source_file TEXT NOT NULL, source_sheet TEXT NOT NULL, source_row INTEGER,
            raw_name TEXT, raw_phone TEXT, detail TEXT
        );
        CREATE TABLE IF NOT EXISTS sheet_report (
            source_file TEXT, source_sheet TEXT, status TEXT, header_row INTEGER,
            name_columns TEXT, phone_columns TEXT, accepted INTEGER, rejected INTEGER,
            note TEXT, PRIMARY KEY(source_file, source_sheet)
        );
        """
    )
    return connection


def insert_candidate(connection: sqlite3.Connection, candidate: ContactCandidate) -> bool:
    existing = connection.execute("SELECT name, confidence FROM contacts WHERE phone=?", (candidate.phone,)).fetchone()
    if existing is None:
        connection.execute(
            """INSERT INTO contacts(phone,name,source_file,source_sheet,source_row,raw_name,raw_phone,confidence)
               VALUES(?,?,?,?,?,?,?,?)""",
            (candidate.phone, candidate.name, candidate.source_file, candidate.source_sheet,
             candidate.source_row, candidate.raw_name, candidate.raw_phone, candidate.confidence),
        )
        return True
    existing_name, existing_confidence = existing
    connection.execute("UPDATE contacts SET occurrences=occurrences+1 WHERE phone=?", (candidate.phone,))
    if candidate.name and (not existing_name or candidate.confidence > existing_confidence or (candidate.confidence == existing_confidence and len(candidate.name) > len(existing_name))):
        connection.execute(
            """UPDATE contacts SET name=?,source_file=?,source_sheet=?,source_row=?,raw_name=?,raw_phone=?,confidence=? WHERE phone=?""",
            (candidate.name, candidate.source_file, candidate.source_sheet, candidate.source_row,
             candidate.raw_name, candidate.raw_phone, candidate.confidence, candidate.phone),
        )
    return False


def process_file(connection: sqlite3.Connection, path: Path, relative: str, config: dict) -> None:
    digest = sha256_file(path)
    duplicate = connection.execute("SELECT path FROM files WHERE sha256=? AND status='processed'", (digest,)).fetchone()
    if duplicate:
        connection.execute(
            "INSERT OR REPLACE INTO files(path,sha256,status,note) VALUES(?,?,?,?)",
            (relative, digest, "duplicate_file", f"Exact duplicate of {duplicate[0]}"),
        )
        connection.commit()
        return

    connection.execute("INSERT OR REPLACE INTO files(path,sha256,status) VALUES(?,?,?)", (relative, digest, "processing"))
    connection.commit()
    iterator_factory = iter_xls if path.suffix.lower() == ".xls" else iter_xlsx
    total_sheets = total_rows = total_accepted = total_rejected = 0

    try:
        for sheet_name, rows, preview in iterator_factory(path):
            total_sheets += 1
            mapping = parse_manual_mapping(config, relative, sheet_name) or detect_columns(preview)
            if mapping is None or not mapping.phone_cols or not (mapping.name_cols or mapping.first_cols or mapping.last_cols):
                connection.execute(
                    "INSERT OR REPLACE INTO sheet_report VALUES(?,?,?,?,?,?,?,?,?)",
                    (relative, sheet_name, "skipped_no_mapping", None, "", "", 0, 0,
                     "No trustworthy name+phone header mapping detected. Add a manual mapping in config.json."),
                )
                continue

            sheet_accepted = sheet_rejected = 0
            for row_number, row in rows:
                if row_number <= mapping.header_row:
                    continue
                total_rows += 1
                name, raw_name = combine_name(row, mapping)
                phone_values: list[tuple[str, str]] = []
                raw_phone_cells: list[str] = []
                for col in mapping.phone_cols:
                    value = row[col - 1] if col - 1 < len(row) else None
                    raw_phone_cells.append(clean_text(value))
                    phone_values.extend(extract_phone_values(value))

                raw_phone = " | ".join(value for value in raw_phone_cells if value)
                if not phone_values:
                    if raw_phone or name:
                        sheet_rejected += 1
                        connection.execute(
                            "INSERT INTO review(reason,source_file,source_sheet,source_row,raw_name,raw_phone,detail) VALUES(?,?,?,?,?,?,?)",
                            ("invalid_or_missing_phone", relative, sheet_name, row_number, raw_name, raw_phone,
                             "Phone column did not contain a valid UAE mobile."),
                        )
                    continue
                if not name:
                    sheet_rejected += len(phone_values)
                    for _, fragment in phone_values:
                        connection.execute(
                            "INSERT INTO review(reason,source_file,source_sheet,source_row,raw_name,raw_phone,detail) VALUES(?,?,?,?,?,?,?)",
                            ("missing_or_invalid_name", relative, sheet_name, row_number, raw_name, fragment,
                             "Valid phone found, but the mapped name field was empty or invalid."),
                        )
                    continue

                confidence = mapping.confidence
                if mapping.source == "manual":
                    confidence = 100
                for phone, fragment in phone_values:
                    candidate = ContactCandidate(name, phone, relative, sheet_name, row_number, raw_name, fragment, confidence)
                    insert_candidate(connection, candidate)
                    sheet_accepted += 1

            total_accepted += sheet_accepted
            total_rejected += sheet_rejected
            connection.execute(
                "INSERT OR REPLACE INTO sheet_report VALUES(?,?,?,?,?,?,?,?,?)",
                (relative, sheet_name, "processed", mapping.header_row,
                 json.dumps([*mapping.name_cols, *mapping.first_cols, *mapping.last_cols]),
                 json.dumps(mapping.phone_cols), sheet_accepted, sheet_rejected,
                 f"Mapping source: {mapping.source}; confidence: {mapping.confidence}"),
            )
            connection.commit()

        connection.execute(
            "UPDATE files SET status='processed',sheets=?,rows_scanned=?,accepted=?,rejected=? WHERE path=?",
            (total_sheets, total_rows, total_accepted, total_rejected, relative),
        )
        connection.commit()
    except Exception as exc:
        connection.rollback()
        connection.execute("UPDATE files SET status='error',note=? WHERE path=?", (f"{type(exc).__name__}: {exc}", relative))
        connection.commit()
        logging.exception("Failed: %s", relative)


def export_csv(connection: sqlite3.Connection, output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    with (output_dir / "contacts_clean.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Name", "Phone Number"])
        writer.writerows(connection.execute("SELECT name,phone FROM contacts ORDER BY name COLLATE NOCASE,phone"))

    with (output_dir / "contacts_audit.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Name", "Phone Number", "Source File", "Sheet", "Row", "Raw Name", "Raw Phone", "Confidence", "Occurrences"])
        writer.writerows(connection.execute(
            "SELECT name,phone,source_file,source_sheet,source_row,raw_name,raw_phone,confidence,occurrences FROM contacts ORDER BY phone"
        ))

    with (output_dir / "contacts_review.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Reason", "Source File", "Sheet", "Row", "Raw Name", "Raw Phone", "Detail"])
        writer.writerows(connection.execute(
            "SELECT reason,source_file,source_sheet,source_row,raw_name,raw_phone,detail FROM review ORDER BY source_file,source_sheet,source_row"
        ))

    with (output_dir / "file_report.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["File", "SHA-256", "Status", "Sheets", "Rows Scanned", "Accepted Rows", "Rejected Rows", "Note"])
        writer.writerows(connection.execute(
            "SELECT path,sha256,status,sheets,rows_scanned,accepted,rejected,note FROM files ORDER BY path"
        ))

    with (output_dir / "sheet_report.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["File", "Sheet", "Status", "Header Row", "Name Columns", "Phone Columns", "Accepted", "Rejected", "Note"])
        writer.writerows(connection.execute(
            "SELECT source_file,source_sheet,status,header_row,name_columns,phone_columns,accepted,rejected,note FROM sheet_report ORDER BY source_file,source_sheet"
        ))

    summary = {
        "unique_contacts": connection.execute("SELECT COUNT(*) FROM contacts").fetchone()[0],
        "duplicate_occurrences": connection.execute("SELECT COALESCE(SUM(occurrences-1),0) FROM contacts").fetchone()[0],
        "review_rows": connection.execute("SELECT COUNT(*) FROM review").fetchone()[0],
        "processed_files": connection.execute("SELECT COUNT(*) FROM files WHERE status='processed'").fetchone()[0],
        "duplicate_files": connection.execute("SELECT COUNT(*) FROM files WHERE status='duplicate_file'").fetchone()[0],
        "error_files": connection.execute("SELECT COUNT(*) FROM files WHERE status='error'").fetchone()[0],
        "skipped_sheets": connection.execute("SELECT COUNT(*) FROM sheet_report WHERE status='skipped_no_mapping'").fetchone()[0],
    }
    (output_dir / "summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")



def excel_phone(value: object) -> str:
    """Preserve the exact phone digits and guarantee a leading 00."""
    phone = clean_text(value)
    if not phone:
        return ""
    if not phone.startswith("00"):
        phone = "00" + phone
    return phone


def export_xlsx(connection: sqlite3.Connection, output_dir: Path) -> None:
    """Export the clean contacts as a genuine Excel workbook."""
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / "contacts_clean.xlsx"

    workbook = Workbook(write_only=True)
    worksheet = workbook.create_sheet("Contacts")

    header_name = WriteOnlyCell(worksheet, value="Name")
    header_phone = WriteOnlyCell(worksheet, value="Phone Number")

    for cell in (header_name, header_phone):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    worksheet.append([header_name, header_phone])
    worksheet.freeze_panes = "A2"
    worksheet.column_dimensions["A"].width = 36
    worksheet.column_dimensions["B"].width = 22

    rows = connection.execute(
        "SELECT name, phone FROM contacts ORDER BY name COLLATE NOCASE, phone"
    )

    for name, phone in rows:
        name_cell = WriteOnlyCell(worksheet, value=name)
        phone_cell = WriteOnlyCell(worksheet, value=excel_phone(phone))

        # Critical: force Excel to preserve both leading zeroes.
        phone_cell.number_format = "@"

        worksheet.append([name_cell, phone_cell])

    workbook.save(output_path)



def discover_files(root: Path) -> list[Path]:
    return sorted(path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and not path.name.startswith("~$"))


def safe_extract_zip(zip_path: Path, destination: Path) -> None:
    with zipfile.ZipFile(zip_path) as archive:
        destination_resolved = destination.resolve()
        for member in archive.infolist():
            target = (destination / member.filename).resolve()
            if destination_resolved not in target.parents and target != destination_resolved:
                raise RuntimeError(f"Unsafe ZIP path: {member.filename}")
        archive.extractall(destination)


def main() -> int:
    parser = argparse.ArgumentParser(description="Strictly extract UAE mobile contacts from Excel files.")
    parser.add_argument("input", type=Path, help="Directory containing Excel files, or a ZIP archive")
    parser.add_argument("--output", type=Path, default=Path("contact-extraction-output"))
    parser.add_argument("--config", type=Path, default=Path(__file__).with_name("config.json"))
    parser.add_argument("--database", type=Path, help="SQLite progress database (defaults inside output directory)")
    parser.add_argument("--reset", action="store_true", help="Delete prior database and rebuild")
    parser.add_argument("--limit", type=int, help="Process only the first N files (for testing)")
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    args.output.mkdir(parents=True, exist_ok=True)
    database = args.database or args.output / "progress.sqlite3"
    if args.reset and database.exists():
        database.unlink()
    config = json.loads(args.config.read_text(encoding="utf-8")) if args.config.exists() else {"files": {}}

    temp_dir: Path | None = None
    if args.input.is_file() and args.input.suffix.lower() == ".zip":
        temp_dir = Path(tempfile.mkdtemp(prefix="uae-contact-extractor-"))
        logging.info("Extracting ZIP to %s", temp_dir)
        safe_extract_zip(args.input, temp_dir)
        input_root = temp_dir
    else:
        input_root = args.input

    try:
        files = discover_files(input_root)
        if args.limit:
            files = files[: args.limit]
        logging.info("Found %d spreadsheet files", len(files))
        connection = initialize_db(database)
        try:
            for index, path in enumerate(files, start=1):
                relative = path.relative_to(input_root).as_posix()
                existing = connection.execute("SELECT status FROM files WHERE path=?", (relative,)).fetchone()
                if existing and existing[0] in {"processed", "duplicate_file"}:
                    logging.info("[%d/%d] Resume skip: %s", index, len(files), relative)
                    continue
                logging.info("[%d/%d] Processing: %s", index, len(files), relative)
                process_file(connection, path, relative, config)
            export_csv(connection, args.output)
            export_xlsx(connection, args.output)
            summary = json.loads((args.output / "summary.json").read_text(encoding="utf-8"))
            logging.info("Complete: %s", json.dumps(summary, ensure_ascii=False))
        finally:
            connection.close()
    finally:
        if temp_dir:
            shutil.rmtree(temp_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
