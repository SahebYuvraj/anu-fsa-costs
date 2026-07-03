#!/usr/bin/env python3
import re
from pathlib import Path
from typing import List, Optional
from openpyxl import load_workbook
from .models import AssemblyTotals
from .text_utils import is_excel_error

# Accept singular/plural for "part(s)"
SECTIONS = ["part", "parts", "process", "fastener", "tooling"]

# EXACT match for the label (avoid "Sub Total needs calculation" noise)
SUBTOTAL_EXACT = re.compile(r"^\s*sub[\s\-]?total\s*$", re.I)
ROW_SCAN_LIMIT = 5000  # safety cap

# ---- header scan config (top-left info box) ----
HEADER_SCAN_ROWS = 30
HEADER_SCAN_COLS = 12

def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s).strip().lower()) if s is not None else ""

def cell_is_numeric(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)

def row_texts_lower(row_cells) -> List[str]:
    out = []
    for c in row_cells:
        v = c.value
        if v is None:
            out.append("")
        elif isinstance(v, str):
            out.append(v.strip().lower())
        else:
            out.append(str(v).strip().lower())
    return out

def first_two_nonempty(texts: List[str]) -> List[str]:
    return [t for t in texts if t][:2]

def is_section_header(texts: List[str]) -> Optional[str]:
    """
    A section header looks like: ['itemorder', '<section>'] in the first two non-empty cells.
    Returns the section name (lowercase) or None.
    """
    tokens = first_two_nonempty(texts)
    if len(tokens) < 2:
        return None
    a, b = tokens[0], tokens[1]
    if a == "itemorder" and b in SECTIONS:
        return b
    return None

def rightmost_numeric_in_row(row_cells) -> Optional[float]:
    # take the last TRUE numeric in the row; round to 2 dp
    val = None
    for c in row_cells:
        if cell_is_numeric(c.value):
            val = round(float(c.value), 2)
    return val

def row_has_error(row_cells) -> bool:
    """True if any cell in the row holds a cached Excel error like '#REF!'."""
    return any(is_excel_error(c.value) for c in row_cells)

def find_assembly_sheet(wb) -> Optional[str]:
    # choose the sheet whose name contains "assembly", else fall back to first
    for name in wb.sheetnames:
        if "assembly" in name.lower():
            return name
    return wb.sheetnames[0] if wb.sheetnames else None

def read_revision(ws) -> Optional[str]:
    """
    Scan the header box area and read the value to the RIGHT of the 'Revision' label.
    """
    max_r = min(ws.max_row, HEADER_SCAN_ROWS)
    max_c = min(ws.max_column, HEADER_SCAN_COLS)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            label = _norm(ws.cell(row=r, column=c).value)
            if label == "revision":
                val = ws.cell(row=r, column=c + 1).value if c + 1 <= ws.max_column else None
                return str(val).strip() if val is not None else None
    return None

class AssemblyExtractor:
    """
    EXACTLY like part_extractor: for each section, capture the *last* 'Sub Total'
    row we see and take the right-most numeric on that row.
    """
    def __init__(self, xlsx_path: Path):
        self.xlsx_path = Path(xlsx_path)

    def extract(self) -> AssemblyTotals:
        if not self.xlsx_path.exists():
            raise FileNotFoundError(self.xlsx_path)

        wb = load_workbook(self.xlsx_path, data_only=True, read_only=True)
        sheet_name = find_assembly_sheet(wb)
        if not sheet_name:
            raise ValueError("No sheet found whose name contains 'Assembly'")
        ws = wb[sheet_name]

        # running results
        last_seen = {"parts": None, "process": None, "fastener": None, "tooling": None}
        issues: List[str] = []

        current_section: Optional[str] = None  # canonical key: parts/process/fastener/tooling
        max_row = min(ws.max_row, ROW_SCAN_LIMIT)

        for _, row_cells in enumerate(ws.iter_rows(min_row=1, max_row=max_row, values_only=False), start=1):
            texts = row_texts_lower(row_cells)

            # 1) Start of a new section?
            header = is_section_header(texts)
            if header is not None:
                # normalize 'part(s)' to 'parts' to match dataclass field
                current_section = "parts" if header in ("part", "parts") else header
                continue

            # 2) If we're inside a section, look for its Sub Total rows (take the last one)
            if current_section is not None:
                # exact-match "sub total" on any cell in the row
                if any(SUBTOTAL_EXACT.match(t) for t in texts if t):
                    val = rightmost_numeric_in_row(row_cells)
                    if val is not None:
                        last_seen[current_section] = val
                    elif row_has_error(row_cells):
                        issues.append(
                            f"{sheet_name}: '{current_section}' Sub Total contains a broken formula "
                            f"(#REF!/#VALUE! etc.) — its cost is likely understated."
                        )
                # otherwise just keep scanning within the same section

        rev = read_revision(ws)

        return AssemblyTotals(
            sheet=sheet_name,
            parts=last_seen["parts"],
            process=last_seen["process"],
            fastener=last_seen["fastener"],
            tooling=last_seen["tooling"],
            revision=rev,
            issues=issues,
        )
