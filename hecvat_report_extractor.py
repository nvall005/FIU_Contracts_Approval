#!/usr/bin/env python3
"""Build HECVAT_Report.csv from HECVAT Excel workbooks and metadata.

The script reads HECVAT_Metadata.csv, then processes every .xlsx workbook
under the configured HECVAT directory. For each workbook, it reads the
'(backend scoring)' worksheet and matches metadata questions against the
'Question' column. The corresponding 'Actual Score' is written under the
question's HECVAT ID (HV1, HV2, ...).

Scoring rules:
  * Question found with a blank Actual Score -> 0
  * Question not found in that workbook -> -1

The resulting CSV contains one row per workbook and one score column per
metadata record, in addition to the leading 'Ticket Number' column.

Usage:
    python hecvat_report_extractor.py
    python hecvat_report_extractor.py --hecvat-dir ./HECVAT \
        --metadata ./HECVAT/HECVAT_Metadata.csv \
        --output ./HECVAT_Report.csv

Dependency:
    pip install openpyxl
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import load_workbook


WORKSHEET_NAME = "(backend scoring)"
METADATA_QUESTION_COLUMN = "Question"
METADATA_ID_COLUMN = "HECVAT ID"
SHEET_QUESTION_COLUMN = "Question"
SHEET_SCORE_COLUMN = "Actual Score"


def normalize_text(value: Any) -> str:
    """Normalize text for resilient, exact question/header matching."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text.casefold()


def read_metadata(metadata_csv: Path) -> List[Dict[str, str]]:
    """Read metadata rows and validate the question text and HECVAT IDs."""
    if not metadata_csv.is_file():
        raise FileNotFoundError(f"HECVAT metadata CSV not found: {metadata_csv}")

    with metadata_csv.open("r", newline="", encoding="utf-8-sig") as csv_file:
        reader = csv.DictReader(csv_file)
        headers = reader.fieldnames or []
        header_lookup = {normalize_text(name): name for name in headers if name}

        question_header = header_lookup.get(normalize_text(METADATA_QUESTION_COLUMN))
        id_header = header_lookup.get(normalize_text(METADATA_ID_COLUMN))
        if not question_header or not id_header:
            raise ValueError(
                f"{metadata_csv} must contain '{METADATA_QUESTION_COLUMN}' and "
                f"'{METADATA_ID_COLUMN}' columns. Found: {headers}"
            )

        metadata: List[Dict[str, str]] = []
        used_ids = set()
        for line_number, raw_row in enumerate(reader, start=2):
            question = str(raw_row.get(question_header) or "").strip()
            hecvat_id = str(raw_row.get(id_header) or "").strip()

            # Ignore completely blank lines, but not partially completed rows.
            if not question and not hecvat_id:
                continue
            if not question:
                raise ValueError(
                    f"Missing Question in {metadata_csv}, line {line_number}."
                )
            if not hecvat_id:
                raise ValueError(
                    f"Missing HECVAT ID in {metadata_csv}, line {line_number}."
                )
            if hecvat_id in used_ids:
                raise ValueError(
                    f"Duplicate HECVAT ID '{hecvat_id}' in {metadata_csv}, "
                    f"line {line_number}."
                )

            used_ids.add(hecvat_id)
            metadata.append({"question": question, "hecvat_id": hecvat_id})

    if not metadata:
        raise ValueError(f"No HECVAT questions were found in {metadata_csv}.")

    return metadata


def locate_header_row(worksheet: Any) -> Tuple[int, int, int]:
    """Return (header row number, Question column index, Actual Score index).

    The worksheet may contain title/instruction rows above its table header.
    Column indexes returned are zero-based.
    """
    question_name = normalize_text(SHEET_QUESTION_COLUMN)
    score_name = normalize_text(SHEET_SCORE_COLUMN)

    for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
        normalized_headers = {
            normalize_text(value): column_index
            for column_index, value in enumerate(row)
            if value is not None and normalize_text(value)
        }
        if question_name in normalized_headers and score_name in normalized_headers:
            return (
                row_number,
                normalized_headers[question_name],
                normalized_headers[score_name],
            )

    raise ValueError(
        f"Could not find both '{SHEET_QUESTION_COLUMN}' and "
        f"'{SHEET_SCORE_COLUMN}' headers in worksheet '{worksheet.title}'."
    )


def extract_ticket_number(workbook_path: Path) -> str:
    """Derive ticket number from '<TicketNumber>_HECVAT.xlsx' filename.

    The '_HECVAT' suffix is removed when present. If it is absent, the
    filename stem is used as the ticket number.
    """
    ticket_number = workbook_path.stem
    if ticket_number.casefold().endswith("_hecvat"):
        ticket_number = ticket_number[:-len("_HECVAT")]
    ticket_number = ticket_number.strip()
    if not ticket_number:
        raise ValueError(f"Could not derive a ticket number from {workbook_path.name}.")
    return ticket_number


def extract_scores(
    workbook_path: Path,
    metadata: Sequence[Dict[str, str]],
) -> Dict[str, Any]:
    """Extract metadata question scores from one HECVAT workbook.

    Matching is case-insensitive and ignores extra whitespace/line breaks,
    but otherwise requires an exact question-text match.
    """
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if WORKSHEET_NAME not in workbook.sheetnames:
            raise ValueError(
                f"Worksheet '{WORKSHEET_NAME}' not found in '{workbook_path.name}'. "
                f"Available worksheets: {', '.join(workbook.sheetnames)}"
            )

        worksheet = workbook[WORKSHEET_NAME]
        header_row, question_col, score_col = locate_header_row(worksheet)

        # Keep the first exact match. Duplicate question text is reported as a
        # warning because the metadata does not provide a unique row key beyond
        # the question itself for this requested matching method.
        score_by_question: Dict[str, Any] = {}
        duplicate_questions = set()

        for row in worksheet.iter_rows(min_row=header_row + 1, values_only=True):
            question_value = row[question_col] if question_col < len(row) else None
            if question_value is None:
                continue

            question_key = normalize_text(question_value)
            if not question_key:
                continue

            score_value = row[score_col] if score_col < len(row) else None
            if question_key in score_by_question:
                duplicate_questions.add(question_key)
                continue
            score_by_question[question_key] = 0 if score_value is None or str(score_value).strip() == "" else score_value

        if duplicate_questions:
            print(
                f"WARNING: {workbook_path.name} contains duplicate question text "
                f"for {len(duplicate_questions)} question(s); the first matching "
                "row was used.",
                file=sys.stderr,
            )

        result: Dict[str, Any] = {}
        for item in metadata:
            question_key = normalize_text(item["question"])
            hecvat_id = item["hecvat_id"]
            # -1 means the question is absent from this HECVAT version.
            # A found question with a blank score is stored as 0 above.
            result[hecvat_id] = score_by_question.get(question_key, -1)

        return result
    finally:
        workbook.close()


def find_hecvat_workbooks(hecvat_dir: Path, recursive: bool = False) -> List[Path]:
    """Return .xlsx HECVAT workbooks in the folder, sorted by filename."""
    if not hecvat_dir.is_dir():
        raise NotADirectoryError(f"HECVAT folder does not exist: {hecvat_dir}")

    candidates = hecvat_dir.rglob("*.xlsx") if recursive else hecvat_dir.glob("*.xlsx")
    workbooks = [
        path for path in candidates
        if path.is_file() and not path.name.startswith("~$")
    ]
    return sorted(workbooks, key=lambda path: str(path).casefold())


def build_hecvat_report(
    hecvat_dir: Path,
    metadata_csv: Path,
    output_csv: Path,
    recursive: bool = False,
) -> Path:
    """Create HECVAT_Report.csv with one row per HECVAT Excel document."""
    metadata = read_metadata(metadata_csv)
    workbook_paths = find_hecvat_workbooks(hecvat_dir, recursive=recursive)

    output_columns = ["Ticket Number"] + [item["hecvat_id"] for item in metadata]
    report_rows: List[Dict[str, Any]] = []
    errors: List[str] = []

    for workbook_path in workbook_paths:
        ticket_number = extract_ticket_number(workbook_path)
        try:
            scores = extract_scores(workbook_path, metadata)
        except Exception as exc:
            # Do not silently create a misleading row of -1 values for a file
            # that could not be read. Continue processing other documents, then
            # report errors clearly and do not write a partial report.
            errors.append(f"{workbook_path.name}: {exc}")
            continue

        report_row: Dict[str, Any] = {"Ticket Number": ticket_number}
        report_row.update(scores)
        report_rows.append(report_row)
        print(f"Processed {workbook_path.name} ({ticket_number}).")

    if errors:
        error_text = "\n  - ".join(errors)
        raise RuntimeError(
            "One or more HECVAT workbooks could not be processed. "
            "No report was written to avoid producing an incomplete dataset:\n  - "
            + error_text
        )

    output_csv.parent.mkdir(parents=True, exist_ok=True)
    with output_csv.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=output_columns)
        writer.writeheader()
        writer.writerows(report_rows)

    print("\nHECVAT report generated successfully.")
    print(f"HECVAT Excel files processed: {len(workbook_paths)}")
    print(f"Report rows (excluding header): {len(report_rows)}")
    print(f"Report columns: {len(output_columns)}")
    print(f"Expected columns: {len(metadata) + 1}")
    print(f"Output: {output_csv.resolve()}")

    return output_csv


def resolve_default_metadata_path(hecvat_dir: Path) -> Path:
    """Find metadata CSV in the current directory or HECVAT folder."""
    configured = os.getenv("HECVAT_METADATA_CSV")
    if configured:
        return Path(configured).expanduser()

    current_dir_candidate = Path.cwd() / "HECVAT_Metadata.csv"
    folder_candidate = hecvat_dir / "HECVAT_Metadata.csv"
    if current_dir_candidate.is_file():
        return current_dir_candidate
    return folder_candidate


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extract HECVAT Actual Scores into HECVAT_Report.csv."
    )
    parser.add_argument(
        "--hecvat-dir",
        type=Path,
        default=Path(os.getenv("HECVAT_FOLDER", "HECVAT")).expanduser(),
        help="Folder containing downloaded HECVAT .xlsx files (default: ./HECVAT).",
    )
    parser.add_argument(
        "--metadata",
        type=Path,
        default=None,
        help="Path to HECVAT_Metadata.csv. Defaults to the current directory, "
             "then the HECVAT folder.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(os.getenv("HECVAT_REPORT_CSV", "HECVAT_Report.csv")).expanduser(),
        help="Output CSV path (default: ./HECVAT_Report.csv).",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Also search subfolders under the HECVAT folder.",
    )
    args = parser.parse_args()

    hecvat_dir = args.hecvat_dir.expanduser()
    metadata_csv = args.metadata.expanduser() if args.metadata else resolve_default_metadata_path(hecvat_dir)
    output_csv = args.output.expanduser()

    try:
        build_hecvat_report(
            hecvat_dir=hecvat_dir,
            metadata_csv=metadata_csv,
            output_csv=output_csv,
            recursive=args.recursive,
        )
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
