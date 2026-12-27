"""Automated PDF and tabular document extraction to validated Excel (.xlsx) workbooks."""

from .extractor import TableData, extract_tables, normalize_cell_value
from .xlsx_writer import build_validation_summary, write_xlsx_workbook

__all__ = [
    "TableData",
    "build_validation_summary",
    "extract_tables",
    "normalize_cell_value",
    "write_xlsx_workbook",
]
__version__ = "1.0.0"
