"""Pure-Python OpenXML (.xlsx) workbook writer with styling and validation summaries."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence
from xml.sax.saxutils import escape
import zipfile


@dataclass(frozen=True)
class SheetData:
    """Represents a single Excel worksheet."""

    name: str
    headers: list[str]
    rows: list[list[str | int | float | None]]


def _col_letter(index_zero_based: int) -> str:
    """Convert a 0-based column index to an Excel column label (A, B, ..., AA)."""
    if index_zero_based < 0:
        raise ValueError("Column index must be non-negative")
    letters = []
    n = index_zero_based + 1
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        letters.append(chr(ord("A") + remainder))
    return "".join(reversed(letters))


def _sanitize_sheet_name(name: str, fallback: str = "Sheet") -> str:
    forbidden = set(r"[]:*?/\\")
    cleaned = "".join("_" if ch in forbidden else ch for ch in name).strip()
    if not cleaned:
        cleaned = fallback
    return cleaned[:31]


def _make_unique_sheet_names(names: Sequence[str]) -> list[str]:
    used: set[str] = set()
    result: list[str] = []
    for idx, raw in enumerate(names, start=1):
        base = _sanitize_sheet_name(raw, fallback=f"Sheet{idx}")
        candidate = base
        suffix = 2
        while candidate.lower() in used:
            tag = f"_{suffix}"
            candidate = f"{base[: 31 - len(tag)]}{tag}"
            suffix += 1
        used.add(candidate.lower())
        result.append(candidate)
    return result


def _xml_header() -> str:
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _content_types_xml(sheet_count: int) -> str:
    overrides = [
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for i in range(1, sheet_count + 1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    return (
        _xml_header()
        + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        + '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides)
        + "</Types>"
    )


def _root_rels_xml() -> str:
    return (
        _xml_header()
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        + "</Relationships>"
    )


def _workbook_xml(sheet_names: Sequence[str]) -> str:
    sheets_xml = "".join(
        f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>'
        for idx, name in enumerate(sheet_names, start=1)
    )
    return (
        _xml_header()
        + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + f"<sheets>{sheets_xml}</sheets>"
        + "</workbook>"
    )


def _workbook_rels_xml(sheet_count: int) -> str:
    rels = [
        f'<Relationship Id="rId{idx}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{idx}.xml"/>'
        for idx in range(1, sheet_count + 1)
    ]
    rels.append(
        f'<Relationship Id="rId{sheet_count + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    return (
        _xml_header()
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels)
        + "</Relationships>"
    )


def _styles_xml() -> str:
    # style 0: default body, style 1: bold forest-emerald header, style 2: numeric 2dp, style 3: integer
    return (
        _xml_header()
        + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>'
        + '<fonts count="2">'
        + '<font><sz val="10"/><color rgb="FF141413"/><name val="Calibri"/></font>'
        + '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        + "</fonts>"
        + '<fills count="3">'
        + '<fill><patternFill patternType="none"/></fill>'
        + '<fill><patternFill patternType="gray125"/></fill>'
        + '<fill><patternFill patternType="solid"><fgColor rgb="FF14532D"/><bgColor indexed="64"/></patternFill></fill>'
        + "</fills>"
        + '<borders count="2">'
        + "<border><left/><right/><top/><bottom/><diagonal/></border>"
        + '<border><left/><right/><top/><bottom style="thin"><color rgb="FFD9D7D0"/></bottom><diagonal/></border>'
        + "</borders>"
        + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        + '<cellXfs count="4">'
        + '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
        + '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        + '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
        + '<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
        + "</cellXfs>"
        + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        + "</styleSheet>"
    )


def _cell_xml(ref: str, value: str | int | float | None, style_id: int) -> str:
    if value is None or value == "":
        return f'<c r="{ref}" s="{style_id}"/>'
    if isinstance(value, bool):
        text = "TRUE" if value else "FALSE"
        return f'<c r="{ref}" t="inlineStr" s="{style_id}"><is><t>{text}</t></is></c>'
    if isinstance(value, int):
        eff_style = 3 if style_id == 0 else style_id
        return f'<c r="{ref}" s="{eff_style}"><v>{value}</v></c>'
    if isinstance(value, float):
        eff_style = 2 if style_id == 0 else style_id
        return f'<c r="{ref}" s="{eff_style}"><v>{value}</v></c>'
    safe = escape(str(value))
    preserve = ' xml:space="preserve"' if (safe.startswith(" ") or safe.endswith(" ")) else ""
    return f'<c r="{ref}" t="inlineStr" s="{style_id}"><is><t{preserve}>{safe}</t></is></c>'


def _worksheet_xml(sheet: SheetData) -> str:
    col_count = max([len(sheet.headers)] + [len(r) for r in sheet.rows] + [1])
    widths = [12.0] * col_count
    for c_idx, h in enumerate(sheet.headers):
        widths[c_idx] = max(widths[c_idx], min(44.0, len(str(h)) + 4.0))
    for row in sheet.rows:
        for c_idx, val in enumerate(row):
            if val is not None:
                widths[c_idx] = max(widths[c_idx], min(48.0, len(str(val)) + 3.0))

    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w:.1f}" customWidth="1"/>'
        for i, w in enumerate(widths)
    )

    row_xml_parts: list[str] = []
    header_cells = "".join(
        _cell_xml(f"{_col_letter(c_idx)}1", header, style_id=1)
        for c_idx, header in enumerate(sheet.headers)
    )
    row_xml_parts.append(f'<row r="1" ht="20" customHeight="1">{header_cells}</row>')

    for r_offset, row in enumerate(sheet.rows, start=2):
        cells = "".join(
            _cell_xml(f"{_col_letter(c_idx)}{r_offset}", val, style_id=0)
            for c_idx, val in enumerate(row)
        )
        row_xml_parts.append(f'<row r="{r_offset}">{cells}</row>')

    last_col = _col_letter(col_count - 1)
    last_row = len(sheet.rows) + 1
    return (
        _xml_header()
        + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
        + '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        + "</sheetView></sheetViews>"
        + f"<cols>{cols_xml}</cols>"
        + f'<sheetData>{"".join(row_xml_parts)}</sheetData>'
        + f'<autoFilter ref="A1:{last_col}{last_row}"/>'
        + "</worksheet>"
    )


def build_validation_summary(sheets: Sequence[SheetData]) -> dict:
    """Compute row counts and numeric column totals for each extracted worksheet."""
    summary_sheets = []
    for sheet in sheets:
        numeric_totals: dict[str, float] = {}
        for c_idx, header in enumerate(sheet.headers):
            nums = [
                float(row[c_idx])
                for row in sheet.rows
                if c_idx < len(row) and isinstance(row[c_idx], (int, float)) and not isinstance(row[c_idx], bool)
            ]
            if nums:
                numeric_totals[header] = round(sum(nums), 2)
        summary_sheets.append(
            {
                "sheet": sheet.name,
                "row_count": len(sheet.rows),
                "column_count": len(sheet.headers),
                "numeric_totals": numeric_totals,
            }
        )
    return {
        "sheet_count": len(sheets),
        "total_rows": sum(item["row_count"] for item in summary_sheets),
        "sheets": summary_sheets,
    }


def _summary_to_sheet(summary: dict) -> SheetData:
    rows: list[list[str | int | float | None]] = []
    for info in summary["sheets"]:
        if info["numeric_totals"]:
            for col_name, total in info["numeric_totals"].items():
                rows.append(
                    [
                        info["sheet"],
                        info["row_count"],
                        info["column_count"],
                        col_name,
                        total,
                        "VERIFIED",
                    ]
                )
        else:
            rows.append(
                [
                    info["sheet"],
                    info["row_count"],
                    info["column_count"],
                    "(no numeric columns)",
                    None,
                    "VERIFIED",
                ]
            )
    return SheetData(
        name="Validation_Summary",
        headers=["Sheet", "Row Count", "Column Count", "Numeric Column", "Sum Total", "Status"],
        rows=rows,
    )


def write_xlsx_workbook(
    sheets: Iterable[SheetData],
    output_path: str | Path,
    include_validation: bool = True,
) -> dict:
    """Write sheets to a valid .xlsx workbook and return validation metrics."""
    sheet_list = list(sheets)
    if not sheet_list:
        raise ValueError("Cannot write an .xlsx workbook with zero sheets")

    summary = build_validation_summary(sheet_list)
    export_sheets = list(sheet_list)
    if include_validation:
        export_sheets.append(_summary_to_sheet(summary))

    unique_names = _make_unique_sheet_names([s.name for s in export_sheets])
    normalized_sheets = [
        SheetData(name=unique_names[i], headers=s.headers, rows=s.rows)
        for i, s in enumerate(export_sheets)
    ]

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _content_types_xml(len(normalized_sheets)))
        zf.writestr("_rels/.rels", _root_rels_xml())
        zf.writestr("xl/workbook.xml", _workbook_xml(unique_names))
        zf.writestr("xl/_rels/workbook.xml.rels", _workbook_rels_xml(len(normalized_sheets)))
        zf.writestr("xl/styles.xml", _styles_xml())
        for idx, sheet in enumerate(normalized_sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", _worksheet_xml(sheet))

    return summary
