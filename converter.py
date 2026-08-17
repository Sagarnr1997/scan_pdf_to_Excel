"""
converter.py
------------
Core PDF -> Excel conversion logic (no Streamlit dependency, so it can be
unit-tested or reused from a CLI/notebook).

Three extraction modes:
  - "tables"  : pulls structured tables via pdfplumber. Works well on
                digitally-created PDFs (exported reports, invoices, etc.)
                that have real vector table lines or aligned text.
  - "text"    : pulls the raw text layer, one row per line. Fallback for
                digital PDFs that don't have detectable table grids.
  - "ocr"     : rasterises each page and runs Tesseract OCR. The only mode
                that works on scanned/photographed pages, because those
                pages have no text layer at all -- they're just images.
                NOTE: Tesseract is trained on printed/typed text. On
                handwritten or cursive content it is unreliable and will
                produce garbled output; it is not a substitute for manual
                review on handwritten documents.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field

import pandas as pd
import pdfplumber
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


@dataclass
class ExtractionResult:
    """Holds one DataFrame per extracted sheet, plus any warnings collected
    along the way (so the UI can surface them without raising)."""
    sheets: dict[str, pd.DataFrame] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


def _safe_sheet_name(name: str, used: set[str]) -> str:
    """Excel sheet names: <=31 chars, no []:*?/\\ characters, unique."""
    name = re.sub(r"[\[\]\:\*\?/\\]", "-", name)[:31] or "Sheet"
    base, i = name, 1
    while name in used:
        suffix = f"_{i}"
        name = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(name)
    return name


def extract_tables(pdf_bytes: bytes, page_from: int, page_to: int) -> ExtractionResult:
    """Table-grid extraction mode via pdfplumber."""
    result = ExtractionResult()
    used_names: set[str] = set()
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pno in range(page_from - 1, page_to):
            page = pdf.pages[pno]
            tables = page.extract_tables()
            if not tables:
                continue
            for tno, raw in enumerate(tables, start=1):
                if not raw or len(raw) < 1:
                    continue
                header, *body = raw
                header = [h if h not in (None, "") else f"col_{i}" for i, h in enumerate(header, 1)]
                df = pd.DataFrame(body, columns=header)
                label = f"Page{pno + 1}" if len(tables) == 1 else f"Page{pno + 1}_T{tno}"
                result.sheets[_safe_sheet_name(label, used_names)] = df
    if not result.sheets:
        result.warnings.append(
            "No table grids were detected on the selected pages. This usually means "
            "either the PDF has no real tables, or it's a scanned/image PDF with no "
            "text layer at all -- try 'Extract all text' or 'OCR' instead."
        )
    return result


def extract_text(pdf_bytes: bytes, page_from: int, page_to: int,
                  split_columns: bool = True) -> ExtractionResult:
    """Plain text-layer extraction, one row per line. If split_columns is
    True, lines are split on runs of 2+ spaces or a tab, which recovers
    simple whitespace-aligned columns without needing a real table grid."""
    result = ExtractionResult()
    used_names: set[str] = set()
    any_text = False
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pno in range(page_from - 1, page_to):
            page = pdf.pages[pno]
            text = page.extract_text() or ""
            lines = [ln for ln in text.split("\n") if ln.strip()]
            if not lines:
                continue
            any_text = True
            if split_columns:
                rows = [re.split(r"\t|\s{2,}", ln.strip()) for ln in lines]
                width = max(len(r) for r in rows)
                rows = [r + [""] * (width - len(r)) for r in rows]
                df = pd.DataFrame(rows, columns=[f"col_{i+1}" for i in range(width)])
            else:
                df = pd.DataFrame({"text": lines})
            result.sheets[_safe_sheet_name(f"Page{pno + 1}", used_names)] = df
    if not any_text:
        result.warnings.append(
            "No selectable text was found on the selected pages. This PDF is most "
            "likely a scanned/photographed document (an image with no text layer) "
            "-- switch to 'OCR' mode instead."
        )
    return result


def extract_ocr(pdf_bytes: bytes, page_from: int, page_to: int,
                 dpi: int = 300, split_columns: bool = True,
                 progress_callback=None) -> ExtractionResult:
    """Rasterise pages and OCR them with Tesseract. Requires poppler
    (pdftoppm) and tesseract to be installed on the host -- see
    packages.txt for Streamlit Cloud deployment."""
    import pytesseract
    from pdf2image import convert_from_bytes

    result = ExtractionResult()
    used_names: set[str] = set()
    images = convert_from_bytes(pdf_bytes, dpi=dpi,
                                 first_page=page_from, last_page=page_to)
    total = len(images)
    for i, img in enumerate(images):
        pno = page_from + i
        text = pytesseract.image_to_string(img)
        lines = [ln for ln in text.split("\n") if ln.strip()]
        if lines:
            if split_columns:
                rows = [re.split(r"\t|\s{2,}", ln.strip()) for ln in lines]
                width = max(len(r) for r in rows)
                rows = [r + [""] * (width - len(r)) for r in rows]
                df = pd.DataFrame(rows, columns=[f"col_{i+1}" for i in range(width)])
            else:
                df = pd.DataFrame({"text": lines})
            result.sheets[_safe_sheet_name(f"Page{pno}", used_names)] = df
        if progress_callback:
            progress_callback((i + 1) / total)
    if not result.sheets:
        result.warnings.append("OCR did not detect any text on the selected pages.")
    else:
        result.warnings.append(
            "OCR output is machine-read best-effort text. Tesseract is trained on "
            "printed/typed characters -- handwritten or cursive content will come "
            "out garbled and needs manual review; don't treat it as final data."
        )
    return result


def sheets_to_excel_bytes(sheets: dict[str, pd.DataFrame], combine: bool = False) -> bytes:
    """Write extracted sheets to an in-memory, nicely formatted .xlsx file."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if combine:
            frames = []
            for name, df in sheets.items():
                tagged = df.copy()
                tagged.insert(0, "Source", name)
                frames.append(tagged)
            combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
            combined.to_excel(writer, sheet_name="Combined", index=False)
        else:
            for name, df in sheets.items():
                df.to_excel(writer, sheet_name=name, index=False)

        # formatting pass: bold navy header, autosized columns, frozen header row
        wb = writer.book
        header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        for ws in wb.worksheets:
            if ws.max_row == 0:
                continue
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col_cells in ws.columns:
                length = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
                col_letter = get_column_letter(col_cells[0].column)
                ws.column_dimensions[col_letter].width = min(max(length + 2, 10), 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()
