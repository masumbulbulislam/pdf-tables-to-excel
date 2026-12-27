"""Generate a verified multi-sheet Excel demo workbook from sample invoice tables."""

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from pdf_tables_to_excel import extract_tables, write_xlsx_workbook  # noqa: E402


def main() -> None:
    sample_in = Path(__file__).parent / "sample_invoice_tables.txt"
    sample_out = Path(__file__).parent / "sample_output.xlsx"
    tables = extract_tables(sample_in)
    summary = write_xlsx_workbook([t.to_sheet() for t in tables], sample_out, include_validation=True)
    print(f"Generated: {sample_out}")
    print(f"Sheets: {summary['sheet_count']} (+ Validation_Summary), total rows: {summary['total_rows']}")
    for s in summary["sheets"]:
        print(f"  - {s['sheet']}: {s['row_count']} rows, totals={s['numeric_totals']}")


if __name__ == "__main__":
    main()
