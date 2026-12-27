"""Command-line interface for pdf-tables-to-excel."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from .extractor import extract_tables
from .xlsx_writer import write_xlsx_workbook


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pdf-tables-to-excel",
        description="Extract PDF / structured table documents into clean, validated Excel (.xlsx) workbooks.",
    )
    parser.add_argument("--input", "-i", required=True, help="Path to input .pdf, .txt, .md, .csv, or .tsv file")
    parser.add_argument("--output", "-o", required=True, help="Destination .xlsx workbook path")
    parser.add_argument("--sheet-name", help="Optional custom sheet name (when extracting a single table)")
    parser.add_argument(
        "--no-validate-sheet",
        action="store_true",
        help="Omit the Validation_Summary worksheet",
    )
    parser.add_argument(
        "--json-summary",
        action="store_true",
        help="Print extracted row counts and numeric column totals as JSON",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    tables = extract_tables(args.input, sheet_name=args.sheet_name)
    if not tables:
        print(f"No structured tables detected in {args.input}", file=sys.stderr)
        return 1

    sheets = [table.to_sheet() for table in tables]
    summary = write_xlsx_workbook(
        sheets,
        output_path=Path(args.output),
        include_validation=not args.no_validate_sheet,
    )

    if args.json_summary:
        print(json.dumps(summary, indent=2))
    else:
        print(
            f"Exported {summary['sheet_count']} table(s), {summary['total_rows']} total rows -> {args.output}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
