import os
import re
from pathlib import Path
from typing import Callable, List, Optional, Tuple

import pymupdf as fitz  # PyMuPDF (fitz alias kept for backward-compatible API)
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SUPPORTED_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
SUPPORTED_PDF_EXTS = {".pdf"}


def collect_input_files(paths: List[str]) -> List[Path]:
    """Expand files and folders into a sorted list of supported image/PDF paths."""
    collected: List[Path] = []
    seen = set()
    for raw in paths:
        p = Path(raw.strip().strip('"'))
        if not p.exists():
            continue
        if p.is_dir():
            for child in sorted(p.iterdir()):
                if child.is_file() and child.suffix.lower() in (SUPPORTED_IMAGE_EXTS | SUPPORTED_PDF_EXTS):
                    resolved = child.resolve()
                    if resolved not in seen:
                        seen.add(resolved)
                        collected.append(resolved)
        elif p.is_file() and p.suffix.lower() in (SUPPORTED_IMAGE_EXTS | SUPPORTED_PDF_EXTS):
            resolved = p.resolve()
            if resolved not in seen:
                seen.add(resolved)
                collected.append(resolved)
    return collected


def render_pdf_to_images(pdf_path: Path, temp_dir: Path, dpi: int = 300) -> List[Path]:
    """Render each page of a PDF to a PNG image at the given DPI."""
    temp_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    images: List[Path] = []
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", pdf_path.stem)
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=dpi)
        out_path = temp_dir / f"{stem}_page_{i + 1:03d}.png"
        pix.save(str(out_path))
        images.append(out_path)
    doc.close()
    return images


def _is_long_digit_or_id(value: str) -> bool:
    """Return True if value is a long number (>= 11 digits) that Excel would truncate."""
    s = value.strip()
    return s.isdigit() and len(s) >= 11


def _parse_html_table(html: str) -> Tuple[List[List[str]], List[Tuple[int, int, int, int]]]:
    """
    Parse an HTML <table> into a 2D grid of strings and a list of merge ranges
    (row_offset, col_offset, rowspan, colspan) using 0-based indices.
    """
    soup = BeautifulSoup(html, "html.parser")
    table = soup.find("table")
    if not table:
        return [], []

    grid: List[List[Optional[str]]] = []
    merges: List[Tuple[int, int, int, int]] = []

    rows = table.find_all("tr")
    for r_idx, tr in enumerate(rows):
        while len(grid) <= r_idx:
            grid.append([])
        c_idx = 0
        for cell in tr.find_all(["td", "th"]):
            while c_idx < len(grid[r_idx]) and grid[r_idx][c_idx] is not None:
                c_idx += 1

            text = " ".join(cell.get_text(" ", strip=True).split())
            rowspan = int(cell.get("rowspan", 1) or 1)
            colspan = int(cell.get("colspan", 1) or 1)

            for dr in range(rowspan):
                while len(grid) <= r_idx + dr:
                    grid.append([])
                for dc in range(colspan):
                    while len(grid[r_idx + dr]) <= c_idx + dc:
                        grid[r_idx + dr].append(None)
                    grid[r_idx + dr][c_idx + dc] = text if (dr == 0 and dc == 0) else ""

            if rowspan > 1 or colspan > 1:
                merges.append((r_idx, c_idx, rowspan, colspan))

            c_idx += colspan

    max_cols = max((len(r) for r in grid), default=0)
    normalized = [[(cell or "") for cell in row] + [""] * (max_cols - len(row)) for row in grid]
    return normalized, merges


def _group_boxes_into_table(rec_texts: List[str], rec_polys) -> List[List[str]]:
    """
    Fallback: group OCR text boxes into rows and columns by Y/X coordinates
    when no explicit HTML table is returned.
    """
    items = []
    for text, poly in zip(rec_texts, rec_polys):
        cleaned = str(text).strip()
        if not cleaned:
            continue
        xs = [pt[0] for pt in poly]
        ys = [pt[1] for pt in poly]
        x_center = sum(xs) / len(xs)
        y_center = sum(ys) / len(ys)
        height = max(ys) - min(ys)
        items.append((y_center, x_center, min(xs), height, cleaned))

    if not items:
        return []

    items.sort(key=lambda it: it[0])
    heights = [it[3] for it in items if it[3] > 0]
    row_tol = (sum(heights) / len(heights) * 0.65) if heights else 15.0

    rows: List[List[Tuple[float, float, str]]] = []
    current_row: List[Tuple[float, float, str]] = []
    current_y = items[0][0]

    for y_c, x_c, x_min, _, text in items:
        if abs(y_c - current_y) <= row_tol:
            current_row.append((x_min, x_c, text))
            current_y = (current_y * (len(current_row) - 1) + y_c) / len(current_row)
        else:
            current_row.sort(key=lambda t: t[0])
            rows.append(current_row)
            current_row = [(x_min, x_c, text)]
            current_y = y_c

    if current_row:
        current_row.sort(key=lambda t: t[0])
        rows.append(current_row)

    # Split any merged "10-digit SIM No + 18+ digit SIM ID" cells into two cells,
    # and strip stray trailing '8' from 11-digit SIM Nos (misread from adjacent SIM ID border).
    normalized_rows: List[List[str]] = []
    for row in rows:
        out_row: List[str] = []
        for _, _, text in row:
            compact = text.replace(" ", "")
            m = re.match(r"^(3\d{9})\s*(89\d{16,})$", compact)
            if m:
                out_row.extend([m.group(1), m.group(2)])
            else:
                m_extra8 = re.match(r"^(3\d{9})8$", compact)
                m_sim_id = re.match(r"^\d(89\d{16,})$", compact)
                if m_extra8:
                    out_row.append(m_extra8.group(1))
                elif m_sim_id:
                    out_row.append(m_sim_id.group(1))
                else:
                    out_row.append(text)
        normalized_rows.append(out_row)

    return normalized_rows


def _write_table_to_sheet(
    ws,
    start_row: int,
    grid: List[List[str]],
    merges: List[Tuple[int, int, int, int]],
    style_header: bool = True,
) -> int:
    """Write a 2D table grid to an openpyxl worksheet with borders and text protection."""
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    header_font = Font(bold=True)

    for r_idx, row in enumerate(grid):
        excel_r = start_row + r_idx
        for c_idx, val in enumerate(row):
            excel_c = c_idx + 1
            text_val = "" if val is None else str(val)
            cell = ws.cell(row=excel_r, column=excel_c, value=text_val)
            cell.data_type = "s"
            cell.number_format = "@"
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if style_header and r_idx == 0:
                cell.fill = header_fill
                cell.font = header_font

    for r_off, c_off, rowspan, colspan in merges:
        ws.merge_cells(
            start_row=start_row + r_off,
            start_column=1 + c_off,
            end_row=start_row + r_off + rowspan - 1,
            end_column=1 + c_off + colspan - 1,
        )

    return start_row + len(grid)


def _auto_fit_columns(ws) -> None:
    """Adjust column widths based on cell content."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = str(cell.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 10), 48)


class TableExtractor:
    """Extracts tables from PDFs and images into Excel using PaddleOCR 3.x."""

    def __init__(self, log_fn: Optional[Callable[[str], None]] = None):
        self.log = log_fn or (lambda msg: None)
        self._structure_engine = None
        self._ocr_engine = None

    def _get_ocr_engine(self):
        if self._ocr_engine is None:
            self.log("Initializing RapidOCR (ONNX)...")
            from rapidocr_onnxruntime import RapidOCR

            self._ocr_engine = RapidOCR()
        return self._ocr_engine

    def _extract_tables_from_image(self, img_path: Path) -> List[Tuple[List[List[str]], List[Tuple[int, int, int, int]]]]:
        """Run RapidOCR on an image and reconstruct table rows/columns by box coordinates."""
        tables: List[Tuple[List[List[str]], List[Tuple[int, int, int, int]]]] = []
        ocr = self._get_ocr_engine()
        result, _ = ocr(str(img_path))
        if result:
            polys = [item[0] for item in result]
            texts = [item[1] for item in result]
            grid = _group_boxes_into_table(texts, polys)
            if grid:
                tables.append((grid, []))
        return tables

    def process_files(
        self,
        input_files: List[Path],
        output_xlsx: Path,
        separate_sheets: bool = False,
        progress_fn: Optional[Callable[[int, int], None]] = None,
    ) -> Path:
        """Process all input PDFs/images and save extracted tables to output_xlsx."""
        temp_dir = output_xlsx.parent / "_temp_pdf_pages"
        work_items: List[Tuple[str, Path]] = []

        for f in input_files:
            if f.suffix.lower() in SUPPORTED_PDF_EXTS:
                self.log(f"Rendering PDF: {f.name} (300 DPI)...")
                pages = render_pdf_to_images(f, temp_dir, dpi=300)
                for idx, page_img in enumerate(pages, start=1):
                    work_items.append((f"{f.stem}_p{idx}", page_img))
            else:
                work_items.append((f.stem, f))

        if not work_items:
            raise ValueError("No valid image or PDF pages found to process.")

        wb = Workbook()
        default_ws = wb.active
        default_ws.title = "Extracted Tables"
        current_row = 1

        total = len(work_items)
        if progress_fn:
            progress_fn(0, total)
        for idx, (label, img_path) in enumerate(work_items, start=1):
            self.log(f"[{idx}/{total}] Extracting tables from {label}...")
            tables = self._extract_tables_from_image(img_path)

            if separate_sheets:
                sheet_name = re.sub(r"[\\/*?:\[\]]", "_", label)[:31]
                ws = default_ws if idx == 1 else wb.create_sheet(title=sheet_name)
                if idx == 1:
                    ws.title = sheet_name
                row_cursor = 1
                for grid, merges in tables:
                    row_cursor = _write_table_to_sheet(ws, row_cursor, grid, merges) + 1
                _auto_fit_columns(ws)
            else:
                ws = default_ws
                ws.cell(row=current_row, column=1, value=f"Source: {label}").font = Font(bold=True, color="1F4E79")
                current_row += 1
                if not tables:
                    ws.cell(row=current_row, column=1, value="(No text/table detected)")
                    current_row += 2
                else:
                    for grid, merges in tables:
                        current_row = _write_table_to_sheet(ws, current_row, grid, merges) + 1

            if progress_fn:
                progress_fn(idx, total)

        if not separate_sheets:
            _auto_fit_columns(default_ws)

        output_xlsx.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(output_xlsx))
        self.log(f"Saved Excel workbook to: {output_xlsx}")
        return output_xlsx
