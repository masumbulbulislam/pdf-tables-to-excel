"""Unit tests for pdf-tables-to-excel extraction, normalization, and OpenXML .xlsx output."""

from pathlib import Path
import tempfile
import unittest
from xml.etree import ElementTree as ET
import zipfile

from pdf_tables_to_excel import (
    build_validation_summary,
    extract_tables,
    normalize_cell_value,
    write_xlsx_workbook,
)

ROOT = Path(__file__).resolve().parent.parent


class TestNormalization(unittest.TestCase):
    def test_currency_and_accounting_values(self) -> None:
        self.assertEqual(normalize_cell_value("$1,250.50"), 1250.5)
        self.assertEqual(normalize_cell_value("₹18,500"), 18500)
        self.assertEqual(normalize_cell_value("($150.00)"), -150.0)
        self.assertAlmostEqual(normalize_cell_value("18%"), 0.18)
        self.assertIsNone(normalize_cell_value("N/A"))
        self.assertEqual(normalize_cell_value("  Cloud   Setup "), "Cloud Setup")


class TestExtractionAndWorkbook(unittest.TestCase):
    def test_extract_sample_multi_table_and_totals(self) -> None:
        sample = ROOT / "examples" / "sample_invoice_tables.txt"
        tables = extract_tables(sample)
        self.assertEqual(len(tables), 2)
        self.assertEqual(tables[0].name, "Invoices_Q4")
        self.assertEqual(len(tables[0].rows), 4)

        summary = build_validation_summary([t.to_sheet() for t in tables])
        self.assertEqual(summary["total_rows"], 7)
        inv_totals = summary["sheets"][0]["numeric_totals"]
        self.assertAlmostEqual(inv_totals["Line Total"], 4500.5, places=2)
        self.assertEqual(inv_totals["Qty"], 7.0)

    def test_xlsx_archive_structure_and_valid_xml(self) -> None:
        sample = ROOT / "examples" / "sample_invoice_tables.txt"
        tables = extract_tables(sample)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "verified.xlsx"
            write_xlsx_workbook([t.to_sheet() for t in tables], out, include_validation=True)
            self.assertTrue(out.exists())
            with zipfile.ZipFile(out, "r") as zf:
                names = set(zf.namelist())
                required = {
                    "[Content_Types].xml",
                    "_rels/.rels",
                    "xl/workbook.xml",
                    "xl/_rels/workbook.xml.rels",
                    "xl/styles.xml",
                    "xl/worksheets/sheet1.xml",
                    "xl/worksheets/sheet2.xml",
                    "xl/worksheets/sheet3.xml",
                }
                self.assertTrue(required.issubset(names))
                for xml_name in names:
                    ET.fromstring(zf.read(xml_name))
                wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
                self.assertIn("Invoices_Q4", wb_xml)
                self.assertIn("Validation_Summary", wb_xml)


    def test_csv_extraction(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            csv_file = Path(tmp) / "sales.csv"
            csv_file.write_text("Item,Amount\nWidget,$45.25\nAddon,$14.75\n", encoding="utf-8")
            tables = extract_tables(csv_file)
            self.assertEqual(len(tables), 1)
            self.assertEqual(tables[0].rows[0][1], 45.25)
            self.assertEqual(tables[0].rows[1][1], 14.75)


if __name__ == "__main__":
    unittest.main()
