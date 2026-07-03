# meta_reader.py
import re
from pathlib import Path
from typing import Optional, Tuple, Dict
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from .models import AssemblyMeta
from .text_utils import clean_text

LABEL_KEYS = {
    "entry no.": "entry_no",
    "system": "system",
    "assembly": "assembly",
    "asm. no.": "asm_no",
    "revision": "revision",
    "details": "details",
    "qty": "qty",
}

MAX_ROWS_SCAN = 60   # top region where your labels live
MAX_COLS_SCAN = 12   # scan the first few columns where labels reside

def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s).strip().lower())

def _find_assembly_sheet_name(wb) -> Optional[str]:
    for name in wb.sheetnames:
        if "assembly" in name.lower():
            return name
    # fallback: first sheet
    return wb.sheetnames[0] if wb.sheetnames else None

def _read_label_value(ws: Worksheet, label_key: str) -> Optional[str]:
    """find a cell whose text == label_key (case-insensitive) and return value in the cell to the right."""
    target = label_key
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAX_ROWS_SCAN),
                                             min_col=1, max_col=MAX_COLS_SCAN, values_only=False), start=1):
        for c_idx, cell in enumerate(row, start=1):
            txt = "" if cell.value is None else _norm(cell.value)
            if txt == target:
                # neighbor to the right (same row, next column)
                if c_idx + 1 <= ws.max_column:
                    neighbor = ws.cell(row=r_idx, column=c_idx + 1).value
                    return str(neighbor).strip() if neighbor is not None else ""
    return None

class AssemblyMetaReader:
    """reads System/Assembly (and other labels) from the Assembly sheet."""
    def __init__(self, xlsx_path: Path):
        self.xlsx_path = Path(xlsx_path)

    def read(self) -> AssemblyMeta:
        if not self.xlsx_path.exists():
            raise FileNotFoundError(self.xlsx_path)
        wb = load_workbook(self.xlsx_path, data_only=True, read_only=True)
        sheet_name = _find_assembly_sheet_name(wb)
        if not sheet_name:
            raise RuntimeError("No sheets found.")
        ws = wb[sheet_name]

        meta = AssemblyMeta()
        for label, attr in LABEL_KEYS.items():
            val = _read_label_value(ws, label)
            setattr(meta, attr, val if val is not None else None)

        # "Assembly"/"Details" often contain unfilled template placeholders
        # like "[Leave Blank]"; treat those as genuinely absent.
        meta.assembly = clean_text(meta.assembly)
        meta.asm_no = clean_text(meta.asm_no)
        meta.details = clean_text(meta.details)

        try:
            meta.qty = float(meta.qty) if meta.qty not in (None, "", "-") else None
        except (TypeError, ValueError):
            meta.qty = None

        return meta
