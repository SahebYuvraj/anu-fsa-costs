# workbook_extractor.py
import re
from pathlib import Path
from typing import List, Tuple

from openpyxl import load_workbook
from .models import PartTotals, AssemblyMeta
from .meta_reader import AssemblyMetaReader
from .part_extractor import PartExtractor

PART_SHEET_RE = re.compile(r"^\s*part\s*0*(\d+)\b", re.I)

class WorkbookExtractor:
    """Coordinates reading meta + all Part subtotals from a workbook (read-only)."""

    def __init__(self, xlsx_path: Path):
        self.xlsx_path = Path(xlsx_path)
        if not self.xlsx_path.exists():
            raise FileNotFoundError(self.xlsx_path)

    def list_part_numbers(self) -> List[int]:
        """Return sorted unique part numbers by scanning sheet names like 'Part 1', 'Part 01', ..."""
        wb = load_workbook(self.xlsx_path, read_only=True, data_only=True)
        nums = []
        for name in wb.sheetnames:
            m = PART_SHEET_RE.search(name)
            if m:
                nums.append(int(m.group(1)))
        return sorted(sorted(set(nums)))

    def read_meta(self) -> AssemblyMeta:
        """Read System/Assembly/etc. from the Assembly page (Step 1 reader)."""
        return AssemblyMetaReader(self.xlsx_path).read()

    def extract_all_parts(self, part_numbers: List[int]) -> List[PartTotals]:
        """Run the PartExtractor for each requested part number."""
        pe = PartExtractor(self.xlsx_path)
        out: List[PartTotals] = []
        for n in part_numbers:
            out.append(pe.extract(n))
        return out
