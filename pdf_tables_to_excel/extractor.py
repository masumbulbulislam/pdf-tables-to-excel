"""Table extraction and cell normalization for PDF, CSV/TSV, and pipe/aligned tables."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path
import re
from typing import Sequence

from .xlsx_writer import SheetData

_NUMERIC_RE = re.compile(r"^\(?[+-]?[$€£₹]?\s*[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?%?\)?$|^\(?[+-]?[$€£₹]?\s*[+-]?\d+(?:\.\d+)?%?\)?$")
_PDF_TEXT_RE = re.compile(r"\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*Tj")
_SEPARATOR_RE = re.compile(r"^[\s|+\-=:_]+$")


@dataclass(frozen=True)
class TableData:
    """Normalized extracted table."""

    name: str
    headers: list[str]
    rows: list[list[str | int | float | None]]

    def to_sheet(self) -> SheetData:
        return SheetData(name=self.name, headers=self.headers, rows=self.rows)


def normalize_cell_value(raw: str | None) -> str | int | float | None:
    """Normalize currency, accounting negatives, percentages, and whitespace."""
    if raw is None:
        return None
    text = re.sub(r"\s+", " ", str(raw)).strip()
    if text == "" or text in {"-", "—", "N/A", "n/a"}:
        return None

    if _NUMERIC_RE.match(text):
        is_accounting_neg = text.startswith("(") and text.endswith(")")
        cleaned = text.strip("()")
        cleaned = re.sub(r"[$€£₹,\s]", "", cleaned)
        is_pct = cleaned.endswith("%")
        if is_pct:
            cleaned = cleaned[:-1]
        try:
            num = float(cleaned)
            if is_accounting_neg:
                num = -abs(num)
            if is_pct:
                return round(num / 100.0, 6)
            if num.is_integer() and "." not in text:
                return int(num)
            return round(num, 4)
        except ValueError:
            return text
    return text


def _pad_and_normalize_rows(
    raw_rows: Sequence[Sequence[str]],
    name: str,
) -> TableData | None:
    cleaned = [[cell.strip() for cell in row] for row in raw_rows if any(c.strip() for c in row)]
    if len(cleaned) < 2:
        return None
    headers = cleaned[0]
    width = max(len(headers), max(len(r) for r in cleaned[1:]))
    if len(headers) < width:
        headers = headers + [f"Column_{i}" for i in range(len(headers) + 1, width + 1)]
    norm_rows: list[list[str | int | float | None]] = []
    for row in cleaned[1:]:
        padded = list(row) + [""] * (width - len(row))
        norm_rows.append([normalize_cell_value(val) for val in padded])
    return TableData(name=name, headers=headers, rows=norm_rows)


def _extract_from_pipe_or_aligned_text(text: str, base_name: str) -> list[TableData]:
    """Parse one or more markdown/pipe or multi-space aligned tables from text."""
    tables: list[TableData] = []
    blocks: list[list[str]] = []
    current: list[str] = []
    pending_title: str | None = None
    block_titles: list[str] = []

    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            if current:
                blocks.append(current)
                block_titles.append(pending_title or f"{base_name}_{len(blocks)}")
                current = []
                pending_title = None
            continue
        if stripped.startswith("#"):
            if current:
                blocks.append(current)
                block_titles.append(pending_title or f"{base_name}_{len(blocks)}")
                current = []
            pending_title = stripped.lstrip("# ").strip()
            continue
        if _SEPARATOR_RE.match(stripped):
            continue
        if "|" in stripped or re.search(r"\S\s{2,}\S", stripped):
            current.append(stripped)
        elif current:
            blocks.append(current)
            block_titles.append(pending_title or f"{base_name}_{len(blocks)}")
            current = []
            pending_title = None

    if current:
        blocks.append(current)
        block_titles.append(pending_title or f"{base_name}_{len(blocks)}")

    for block, title in zip(blocks, block_titles):
        if all("|" in ln for ln in block):
            raw_rows = [
                [c.strip() for c in ln.strip("|").split("|")]
                for ln in block
            ]
        else:
            raw_rows = [re.split(r"\s{2,}", ln.strip()) for ln in block]
        table = _pad_and_normalize_rows(raw_rows, name=title)
        if table:
            tables.append(table)
    return tables


def _extract_from_delimited(path: Path, delimiter: str) -> list[TableData]:
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        raw_rows = list(csv.reader(fh, delimiter=delimiter))
    table = _pad_and_normalize_rows(raw_rows, name=path.stem)
    return [table] if table else []


def _extract_text_layer_from_pdf_bytes(pdf_bytes: bytes) -> str:
    """Best-effort stdlib extractor for uncompressed text-layer PDFs."""
    decoded = pdf_bytes.decode("latin-1", errors="ignore")
    chunks = _PDF_TEXT_RE.findall(decoded)
    lines = []
    for raw in chunks:
        unescaped = raw.replace(r"\(", "(").replace(r"\)", ")").replace(r"\\", "\\")
        if unescaped.strip():
            lines.append(unescaped.strip())
    return "\n".join(lines)


def _extract_from_pdf(path: Path) -> list[TableData]:
    """Use pdfplumber if installed; otherwise fall back to stdlib text-layer parser."""
    try:
        import pdfplumber  # type: ignore

        tables: list[TableData] = []
        with pdfplumber.open(str(path)) as pdf:
            for p_idx, page in enumerate(pdf.pages, start=1):
                extracted = page.extract_tables() or []
                for t_idx, raw_table in enumerate(extracted, start=1):
                    cleaned_rows = [[c or "" for c in row] for row in raw_table if row]
                    table = _pad_and_normalize_rows(
                        cleaned_rows,
                        name=f"Page{p_idx}_T{t_idx}",
                    )
                    if table:
                        tables.append(table)
        if tables:
            return tables
    except ImportError:
        pass

    text = _extract_text_layer_from_pdf_bytes(path.read_bytes())
    return _extract_from_pipe_or_aligned_text(text, base_name=path.stem)


def extract_tables(input_path: str | Path, sheet_name: str | None = None) -> list[TableData]:
    """Extract normalized tables from .pdf, .csv, .tsv, or structured .txt/.md files."""
    path = Path(input_path)
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    suffix = path.suffix.lower()
    if suffix == ".pdf":
        tables = _extract_from_pdf(path)
    elif suffix == ".csv":
        tables = _extract_from_delimited(path, delimiter=",")
    elif suffix == ".tsv":
        tables = _extract_from_delimited(path, delimiter="\t")
    else:
        content = path.read_text(encoding="utf-8-sig")
        tables = _extract_from_pipe_or_aligned_text(content, base_name=sheet_name or path.stem)

    if sheet_name and len(tables) == 1:
        t = tables[0]
        return [TableData(name=sheet_name, headers=t.headers, rows=t.rows)]
    return tables
