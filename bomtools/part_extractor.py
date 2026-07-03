# part_extractor.py
import re
from pathlib import Path
from typing import List, Optional
from openpyxl import load_workbook
from .models import PartTotals
from .text_utils import clean_text, is_excel_error

SECTIONS = ["material", "process", "fastener", "tooling"]
SUBTOTAL_PAT = re.compile(r"\bsub[\s\-]?total\b", re.I)
ROW_SCAN_LIMIT = 5000  # safety cap

# ---- header scan config (top-left info box) ----
HEADER_LABELS = {
    "part no.": "part_no_text",
    "part no":  "part_no_text",
    "revision": "revision",
    "qty":      "qty",
    "details":  "part_desc",
    "part":     "part_label",   # short name, e.g. "Torsion bar" — fallback description
}
HEADER_SCAN_ROWS = 30   # scan only the top area where the box lives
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
    tokens = first_two_nonempty(texts)
    if len(tokens) < 2:
        return None
    a, b = tokens[0], tokens[1]
    if a == "itemorder" and b in SECTIONS:
        return b
    return None

def rightmost_numeric_in_row(row_cells) -> Optional[float]:
    # keep your 2dp rounding to avoid floats like 12.4169598
    val = None
    for c in row_cells:
        if cell_is_numeric(c.value):
            val = round(float(c.value), 2)
    return val

def row_has_error(row_cells) -> bool:
    """True if any cell in the row holds a cached Excel error like '#REF!'."""
    return any(is_excel_error(c.value) for c in row_cells)

def sheet_for_part(wb, part_number: int) -> Optional[str]:
    # exact 'Part N' (handles "Part 1", "Part   01", etc.; not "Part 12" for N=1)
    pat = re.compile(rf"\bpart\b\s*0*{part_number}\b", re.I)
    for name in wb.sheetnames:
        if pat.search(name):
            return name
    return None

def read_header_fields(ws):
    """
    Scan the header box area and read values to the RIGHT of these labels:
    Part No., Revision, Qty, Details.
    """
    out = {"part_no_text": None, "revision": None, "qty": None, "part_desc": None, "part_label": None}
    max_r = min(ws.max_row, HEADER_SCAN_ROWS)
    max_c = min(ws.max_column, HEADER_SCAN_COLS)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            label = _norm(ws.cell(row=r, column=c).value)
            if label in HEADER_LABELS:
                # read neighbor to the right (same row)
                val = ws.cell(row=r, column=c + 1).value if c + 1 <= ws.max_column else None
                key = HEADER_LABELS[label]
                out[key] = str(val).strip() if val is not None else None
    # coerce qty to float if possible
    try:
        if out["qty"] not in (None, "", "-"):
            out["qty"] = float(out["qty"])
        else:
            out["qty"] = None
    except Exception:
        out["qty"] = None
    return out

class PartExtractor:
    """Extracts Material/Process/Fastener/Tooling subtotals + header fields for ONE 'Part N' sheet."""
    def __init__(self, xlsx_path: Path):
        self.xlsx_path = Path(xlsx_path)

    def extract(self, part_number: int) -> PartTotals:
        if not self.xlsx_path.exists():
            raise FileNotFoundError(self.xlsx_path)

        wb = load_workbook(self.xlsx_path, data_only=True, read_only=True)
        sheet_name = sheet_for_part(wb, part_number)
        if not sheet_name:
            raise ValueError(f"No sheet found for exact 'Part {part_number}'")
        ws = wb[sheet_name]

        # 1) header fields (Part No., Revision, Qty, Details)
        hdr = read_header_fields(ws)

        # 2) section scan for subtotals (unchanged logic)
        results = {s: None for s in SECTIONS}
        issues: List[str] = []
        current_section: Optional[str] = None
        max_row = min(ws.max_row, ROW_SCAN_LIMIT)

        for _, row_cells in enumerate(ws.iter_rows(min_row=1, max_row=max_row, values_only=False), start=1):
            texts = row_texts_lower(row_cells)

            header = is_section_header(texts)
            if header is not None:
                current_section = header
                continue

            if current_section is not None and any(SUBTOTAL_PAT.search(t) for t in texts if t):
                val = rightmost_numeric_in_row(row_cells)
                if val is not None:
                    prev = results[current_section]
                    results[current_section] = val if prev is None else (float(prev) + val)
                elif row_has_error(row_cells):
                    issues.append(
                        f"{sheet_name}: '{current_section}' Sub Total contains a broken formula "
                        f"(#REF!/#VALUE! etc.) — its cost is likely understated."
                    )
                current_section = None

        # Prefer the filled-in "Details" description; fall back to the short
        # "Part" label, then a generic name — never leave two different parts
        # both showing the same unfilled placeholder text.
        part_desc = (
            clean_text(hdr.get("part_desc"))
            or clean_text(hdr.get("part_label"))
            or f"Part {part_number}"
        )

        return PartTotals(
            sheet=sheet_name,
            part_number=part_number,
            material=results["material"],
            process=results["process"],
            fastener=results["fastener"],
            tooling=results["tooling"],
            # header metadata:
            part_no_text=hdr.get("part_no_text"),
            revision=hdr.get("revision"),
            qty=hdr.get("qty"),
            part_desc=part_desc,
            issues=issues,
        )
