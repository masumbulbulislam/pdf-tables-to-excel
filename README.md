# pdf-tables-to-excel

Extract PDF and structured tabular documents into clean, styled, validated Excel (`.xlsx`) workbooks — complete with automatic currency/number normalization, freeze panes, auto-filters, and a `Validation_Summary` reconciliation sheet.

> Reference open-source engineering build by [Masum Bulbul Islam](https://masumbulbulislam.github.io).

## Key Features

- **Zero-dependency core:** Generates valid OpenXML `.xlsx` workbooks using pure Python 3.10+ stdlib (no heavy Excel runtime needed).
- **Binary PDF support:** Automatically uses `pdfplumber` when installed for complex multi-page PDF layouts, with a built-in fallback parser for pipe-delimited, whitespace-aligned, CSV, TSV, and text-layer PDF streams.
- **Financial normalization:** Converts `$1,250.50`, `₹18,500`, `€240.75`, `£610.00`, accounting negatives `($150.00)`, and percentages `18%` into real Excel numeric types.
- **Built-in reconciliation:** Appends a `Validation_Summary` worksheet showing extracted row counts, column counts, and numeric column totals for auditability.
- **Presentation-ready styling:** Forest-emerald bold headers, thin row borders, frozen header row, auto-filter, and auto-adjusted column widths.

## Quick Start

```bash
# Run CLI on the included multi-table sample
python3 -m pdf_tables_to_excel \
  --input examples/sample_invoice_tables.txt \
  --output examples/sample_output.xlsx \
  --json-summary

# Or regenerate the demo workbook
python3 examples/generate_demo.py
```

For complex scanned/bordered binary PDFs, install the optional parser:

```bash
pip install -r requirements.txt
```

## Example Validation Output

| Sheet | Row Count | Column Count | Numeric Column | Sum Total | Status |
|---|---:|---:|---|---:|---|
| `Invoices_Q4` | 4 | 5 | `Qty` | `7` | `VERIFIED` |
| `Invoices_Q4` | 4 | 5 | `Line Total` | `4,500.50` | `VERIFIED` |
| `Regional_Disbursements` | 3 | 4 | `Amount` | `19,350.75` | `VERIFIED` |

## Run Tests

```bash
python3 -m unittest discover -s tests -v
```

## License

MIT © 2026 Masum Bulbul Islam
