# models.py
from dataclasses import dataclass, field
from typing import Optional, Dict, Any, List


@dataclass
class AssemblyTotals:
    """Assembly sheet totals (top-level)."""
    sheet: str
    parts: Optional[float] = None
    process: Optional[float] = None
    fastener: Optional[float] = None
    tooling: Optional[float] = None
    revision: Optional[str] = None  # from Assembly page top box
    issues: List[str] = field(default_factory=list)  # e.g. "#REF! found in Fastener section"

    def as_dict(self) -> Dict[str, Any]:
        return {
            "Sheet": self.sheet,
            "Parts": self.parts,
            "Process": self.process,
            "Fastener": self.fastener,
            "Tooling": self.tooling,
            "Total": self.total,          # convenience aggregate
            "Revision": self.revision,
        }

    @property
    def total(self) -> Optional[float]:
        vals = [v for v in (self.parts, self.process, self.fastener, self.tooling) if v is not None]
        return round(sum(vals), 2) if vals else None


@dataclass
class AssemblyMeta:
    """Metadata from the Assembly page header box."""
    entry_no: Optional[str] = None
    system: Optional[str] = None
    assembly: Optional[str] = None
    asm_no: Optional[str] = None
    revision: Optional[str] = None
    details: Optional[str] = None
    qty: Optional[float] = None

    def as_dict(self) -> Dict[str, Optional[str]]:
        return {
            "Entry No.": self.entry_no,
            "System": self.system,
            "Assembly": self.assembly,
            "ASM. No.": self.asm_no,
            "Revision": self.revision,
            "Details": self.details,
            "Qty": self.qty,
        }


@dataclass
class PartTotals:
    """Per-part sheet totals plus header fields."""
    sheet: str
    part_number: int
    material: Optional[float] = None
    process: Optional[float] = None
    fastener: Optional[float] = None
    tooling: Optional[float] = None
    part_no_text: Optional[str] = None   # raw text in header; writer will zero-pad as needed
    revision: Optional[str] = None       # e.g., "01"
    qty: Optional[float] = None          # may be None if blank
    part_desc: Optional[str] = None
    issues: List[str] = field(default_factory=list)

    def as_dict(self) -> Dict[str, Any]:
        # Use Any here since values include str/int/float/None
        return {
            "Sheet": self.sheet,
            "Part": self.part_number,
            "Material": self.material,
            "Process": self.process,
            "Fastener": self.fastener,
            "Tooling": self.tooling,
        }

    @property
    def total(self) -> Optional[float]:
        """Convenience: sum of non-None component costs, rounded to 2 dp; None if all are None."""
        values = [v for v in (self.material, self.process, self.fastener, self.tooling) if v is not None]
        if not values:
            return None
        return round(sum(values), 2)


@dataclass
class SystemRoute:
    """Where a source file's assembly should be written in the BOM workbook."""
    code: str            # e.g. "BR"
    name: str             # e.g. "Brake System"
    sheet_name: str       # e.g. "BR - BOM" (or a shared single-sheet BOM)


@dataclass
class AssemblyRunResult:
    """Summary of one source file's contribution to the BOM, for reporting."""
    source_file: str
    system_code: str
    system_name: str
    sheet_name: str
    assembly_desc: str
    assembly_no: str
    assembly_is_new: bool
    parts_inserted: int = 0
    parts_updated: int = 0
    assembly_total: float = 0.0
    parts_total: float = 0.0
    issues: List[str] = field(default_factory=list)


@dataclass
class SystemSummary:
    code: str
    name: str
    sheet_name: str
    material: float = 0.0
    process: float = 0.0
    fastener: float = 0.0
    tooling: float = 0.0
    extended: float = 0.0


@dataclass
class RunReport:
    """Everything a caller (CLI/UI) needs to show the user after a batch run."""
    assemblies: List[AssemblyRunResult] = field(default_factory=list)
    issues: List[str] = field(default_factory=list)
    system_summaries: List[SystemSummary] = field(default_factory=list)

    @property
    def grand_total(self) -> float:
        return round(sum(s.extended for s in self.system_summaries), 2)
