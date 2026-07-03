# system_routing.py
"""
Decides which sheet of the master BOM workbook a source assembly belongs in.

This is the fix for the main correctness bug in the old pipeline: it used to
always write into whichever sheet happened to score highest across the whole
workbook (in practice always "BR - BOM"), regardless of which vehicle system
the source file actually described. Every system's BOM sheet has an
identical column layout, so nothing about probing columns alone can tell
them apart — the routing has to come from the source file's own "System"
field instead.
"""
import re
from typing import Dict, List, Optional, Tuple

from .models import SystemRoute
from . import bom_probe

_CODE_CLEAN_RE = re.compile(r"[^A-Za-z0-9]")


def parse_system_code(raw: Optional[str]) -> str:
    """"BR - Brake System" -> "BR"; bare "SU" -> "SU"."""
    if not raw:
        return ""
    raw = raw.strip()
    code_part = raw.split("-", 1)[0] if "-" in raw else raw
    return _CODE_CLEAN_RE.sub("", code_part).upper()


def parse_system_name(raw: Optional[str]) -> Optional[str]:
    """"BR - Brake System" -> "Brake System"; bare "SU" -> None (unknown from this field alone)."""
    if not raw or "-" not in raw:
        return None
    name = raw.split("-", 1)[1].strip()
    return name or None


class SystemDirectory:
    """
    The code -> (name, sheet) map for one specific BOM workbook, built by
    reading the workbook itself (Cost Summary sheet + sheet names) rather
    than hard-coding FSAE system codes, so it keeps working if the team
    renames or adds a system.
    """

    def __init__(self, wb):
        self._sheets: Dict[str, str] = bom_probe.list_system_sheets(wb)   # code -> sheet name
        self._names: Dict[str, str] = bom_probe.read_cost_summary_directory(wb)  # code -> full name
        self._single_sheet: Optional[str] = None
        if not self._sheets:
            # No "<CODE> - BOM" tabs: probably the plain single-tab template
            # (one "BOM" sheet holds every system, distinguished by its own
            # "Vehicle System" column instead of by which sheet it's on).
            candidates = [n for n in wb.sheetnames if n.strip().lower() == "bom"]
            if candidates:
                self._single_sheet = candidates[0]

    def known_codes(self) -> List[str]:
        return sorted(set(self._sheets) | set(self._names))

    @property
    def is_single_sheet(self) -> bool:
        return self._single_sheet is not None

    @property
    def single_sheet_name(self) -> Optional[str]:
        return self._single_sheet

    def all_routes(self) -> List[SystemRoute]:
        """Every known system with its resolved (name, sheet). Empty in single-sheet mode."""
        return [
            SystemRoute(code=code, name=self._names.get(code, code), sheet_name=sheet_name)
            for code, sheet_name in sorted(self._sheets.items())
        ]

    def resolve(self, raw_system_field: str, source_label: str) -> Tuple[SystemRoute, List[str]]:
        """Returns (route, warnings). Raises ValueError if routing is impossible."""
        warnings: List[str] = []
        code = parse_system_code(raw_system_field)
        if not code:
            raise ValueError(
                f"{source_label}: the Assembly sheet's 'System' field is blank — "
                f"cannot tell which vehicle system this belongs to."
            )

        name = parse_system_name(raw_system_field) or self._names.get(code)
        if not name:
            name = code
            warnings.append(
                f"{source_label}: could not find a full display name for system '{code}' "
                f"(source field was just '{code}', and it isn't listed in the BOM's Cost Summary "
                f"sheet either) — using '{code}' as the Vehicle System name."
            )

        if self._single_sheet:
            return SystemRoute(code=code, name=name, sheet_name=self._single_sheet), warnings

        sheet_name = self._sheets.get(code)
        if not sheet_name:
            known = ", ".join(self.known_codes()) or "(none found)"
            raise ValueError(
                f"{source_label}: system code '{code}' (parsed from '{raw_system_field}') has no "
                f"matching '{code} - BOM' sheet in the target BOM workbook. Known systems: {known}. "
                f"Add that sheet first, or fix the source file's 'System' field."
            )

        return SystemRoute(code=code, name=name, sheet_name=sheet_name), warnings
