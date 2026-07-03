# text_utils.py
"""Shared helpers for reading messy, human-filled Excel cells consistently."""
import re
from typing import Optional

# Excel caches the last computed value for a broken formula as one of these
# literal strings. openpyxl (data_only=True) reads that cached string, so a
# broken source formula silently looks like "no number here" unless we check
# for these explicitly.
EXCEL_ERROR_STRINGS = {
    "#REF!", "#DIV/0!", "#VALUE!", "#N/A", "#NAME?", "#NULL!", "#NUM!",
}

# Template placeholder text like "[Enter Details Here]" or "[Leave Blank]"
# left un-filled by whoever completed the source workbook.
_PLACEHOLDER_RE = re.compile(r"^\s*\[.*\]\s*$")


def is_excel_error(value) -> bool:
    return isinstance(value, str) and value.strip().upper() in EXCEL_ERROR_STRINGS


def clean_text(value) -> Optional[str]:
    """Normalize a cell value to stripped text, or None if blank/placeholder."""
    if value is None:
        return None
    s = str(value).strip()
    if not s or _PLACEHOLDER_RE.match(s):
        return None
    return s


def norm_key(value) -> str:
    """Lowercase, whitespace-collapsed text for use as a matching/lookup key."""
    s = clean_text(value) or ""
    return re.sub(r"\s+", " ", s).lower()


def read_label_value(ws, label: str, max_rows: int = 30, max_cols: int = 12, look_ahead: int = 3):
    """
    Scan the top-left corner of a worksheet for a cell whose normalized text
    equals `label`, and return the value of the nearest non-blank cell to
    its right (within `look_ahead` columns). Used for the small "Label |
    Value" header boxes throughout these workbooks — some (Assembly/Part
    sheets) put the value immediately adjacent, others (the Details/cover
    page box) leave a blank spacer column in between, so we scan forward
    rather than assuming a fixed offset.
    """
    target = re.sub(r"\s+", " ", label.strip().lower())
    max_r = min(ws.max_row, max_rows)
    max_c = min(ws.max_column, max_cols)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            cell_val = ws.cell(row=r, column=c).value
            if cell_val is None:
                continue
            text = re.sub(r"\s+", " ", str(cell_val).strip().lower())
            if text == target:
                for offset in range(1, look_ahead + 1):
                    nc = c + offset
                    if nc > ws.max_column:
                        break
                    neighbor = ws.cell(row=r, column=nc).value
                    if neighbor is not None and str(neighbor).strip() != "":
                        return neighbor
                return None
    return None
