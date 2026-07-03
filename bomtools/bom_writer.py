# bom_writer.py
"""
Batch engine that reads one or more "Assembly_Cost_*.xlsx" source workbooks
and upserts their assembly + parts into the correct sheet(s) of a master
FSAE Cost Report BOM workbook, then recomputes every total (per row, per
sheet Area Total, and the Cost Summary sheet) as plain numeric values.

Design notes (why this looks the way it does):

* Routing: a workbook like Cost_Report_BOM_automated.xlsx has one sheet per
  vehicle system ("BR - BOM", "SU - BOM", ...) with identical column
  layouts. Which sheet a source file belongs on can only be determined from
  its own "System" field (see system_routing.py) — not by re-probing the
  target workbook, since every system sheet looks the same.

* Row reuse over row insertion: these sheets ship with many pre-formatted
  blank rows before their "Area Total" row. We fill those in first, and
  only fall back to `insert_rows` (which shifts the Area Total down) once
  they're exhausted. This minimises the amount of row-shifting we ever do.

* No reliance on Excel formulas for totals: openpyxl neither recalculates
  formulas nor updates cross-sheet references when rows are inserted, so a
  formula-based Total/Extended Cost/Cost Summary silently goes stale the
  moment a row is inserted anywhere above it (this is exactly how the
  pre-existing workbook ended up with '#REF!' in most of its Cost Summary
  rows). Every cost figure this module writes — per-row Total/Extended
  Cost, each sheet's Area Total, and the whole Cost Summary sheet — is
  instead computed directly in Python from the underlying Material/Process/
  Fastener/Tooling numbers and written as a plain value, every run. That
  makes correctness independent of Excel ever recalculating anything.
"""
import csv
import re
from collections import deque
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from . import bom_probe
from .bom_probe import probe_bom, as_text, norm
from .meta_reader import AssemblyMetaReader
from .assembly_extractor import AssemblyExtractor
from .part_extractor import PartExtractor
from .workbook_extractor import WorkbookExtractor
from .system_routing import SystemDirectory
from .text_utils import clean_text, norm_key, read_label_value
from .models import AssemblyRunResult, RunReport, SystemSummary

ROW_SCAN_LIMIT = 5000

# ---------- small text/number helpers ----------

def zpad_digits(x, width: int) -> str:
    if x is None or str(x).strip() == "":
        return ""
    digits = re.sub(r"\D", "", str(x))
    return digits.zfill(width) if digits else ""

def _to_int(v) -> Optional[int]:
    if v in (None, ""):
        return None
    digits = re.sub(r"\D", "", str(v))
    return int(digits) if digits else None

def _cell_float(ws, row: int, col_idx: Optional[int]) -> float:
    if col_idx is None:
        return 0.0
    v = ws.cell(row=row, column=col_idx).value
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return 0.0

def compute_apn(entry_no: str, year2: str, system_code: str, assembly_no: str,
                 level, part_no: str, revision: str) -> str:
    level_s = as_text(level)
    if not (entry_no and year2 and system_code and assembly_no and level_s and part_no and revision):
        return ""
    return f"{entry_no}-{year2}-{system_code}-{assembly_no}{level_s}{part_no}-{revision}"

def find_area_total_row(ws) -> Optional[int]:
    for r in range(ws.max_row, 1, -1):
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        if any(isinstance(v, str) and "area total" in v.lower() for v in row_vals):
            return r
    return None

def copy_row_style(ws, src_row: int, dst_row: int, col_start: int, col_end: int):
    try:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    except Exception:
        pass
    for c in range(col_start, col_end + 1):
        s = ws.cell(row=src_row, column=c)
        d = ws.cell(row=dst_row, column=c)
        try:
            d.font = copy(s.font)
            d.fill = copy(s.fill)
            d.border = copy(s.border)
            d.alignment = copy(s.alignment)
            d.number_format = s.number_format
            d.protection = copy(s.protection)
        except Exception:
            continue

def read_vehicle_constants(wb) -> Tuple[str, str, List[str]]:
    """Vehicle Entry Number + Year (2-digit), read once from wherever they live."""
    issues: List[str] = []
    details_name = next((n for n in wb.sheetnames if n.strip().lower() == "details"), None)
    bom_name = next((n for n in wb.sheetnames if n.strip().lower() == "bom"), None)
    search_order = [n for n in (details_name, bom_name) if n] or list(wb.sheetnames)

    entry_no = year = None
    for name in search_order:
        ws = wb[name]
        if entry_no is None:
            v = read_label_value(ws, "Vehicle Entry Number")
            if v is not None and str(v).strip():
                entry_no = str(v).strip()
        if year is None:
            v = read_label_value(ws, "Year")
            if v is not None and str(v).strip():
                year = str(v).strip()
        if entry_no and year:
            break

    if not entry_no:
        issues.append("Could not find 'Vehicle Entry Number' anywhere in the BOM workbook; "
                       "Assembly/Part Number codes will be left blank.")
        entry_no = ""
    year2 = (year or "")[-2:]
    if not year2:
        issues.append("Could not find 'Year' anywhere in the BOM workbook; "
                       "Assembly/Part Number codes will be left blank.")
    return entry_no, year2, issues


# ---------- sheet cursor: tracks one system sheet's write state across the whole batch run ----------

@dataclass
class SheetCursor:
    sheet_name: str
    ws: object
    idx: Dict[str, int]
    header_bottom: int
    area_row: int
    template_row: int
    available: "deque[int]" = field(default_factory=deque)
    assembly_index: Dict[str, Tuple[int, str]] = field(default_factory=dict)   # "CODE::desc" -> (row, assembly_no)
    part_index: Dict[Tuple[str, str], int] = field(default_factory=dict)      # (assembly_no, key) -> row
    next_assembly_no: int = 1


def open_cursor(wb, bom_path: Path, sheet_name: str) -> SheetCursor:
    _sheet, row1, row2, cmap = probe_bom(bom_path, sheet_name=sheet_name, wb=wb)
    idx = {k: column_index_from_string(v["col"]) for k, v in cmap.items()}
    for required in ("assembly_no", "level", "part_no", "assembly_desc"):
        if required not in idx:
            raise ValueError(f"Sheet '{sheet_name}': couldn't find a '{required}' column — "
                              f"the BOM layout doesn't match what this tool expects.")

    ws = wb[sheet_name]
    header_bottom = row2 if row2 else row1
    area_row = find_area_total_row(ws) or (ws.max_row + 1)
    first_data_row = header_bottom + 1
    template_row = first_data_row if first_data_row < area_row else header_bottom

    short_code_col = idx["vehicle_system"] + 1 if "vehicle_system" in idx else None
    desc_col = idx["assembly_desc"]
    partdesc_col = idx.get("part_desc")
    asmno_col = idx["assembly_no"]
    level_col = idx["level"]
    partno_col = idx["part_no"]

    available: "deque[int]" = deque()
    assembly_index: Dict[str, Tuple[int, str]] = {}
    part_index: Dict[Tuple[str, str], int] = {}
    max_assembly_no = 0

    for r in range(first_data_row, area_row):
        asmno_raw = ws.cell(row=r, column=asmno_col).value
        level_raw = ws.cell(row=r, column=level_col).value
        partno_raw = ws.cell(row=r, column=partno_col).value
        desc_raw = ws.cell(row=r, column=desc_col).value
        partdesc_raw = ws.cell(row=r, column=partdesc_col).value if partdesc_col else None
        code_raw = ws.cell(row=r, column=short_code_col).value if short_code_col else None

        asmno_int = _to_int(asmno_raw)
        if asmno_int:
            max_assembly_no = max(max_assembly_no, asmno_int)

        is_blank = all(v in (None, "") for v in (asmno_raw, level_raw, partno_raw, desc_raw, partdesc_raw))
        if is_blank:
            available.append(r)
            continue

        level_int = _to_int(level_raw)
        partno_padded_existing = zpad_digits(partno_raw, 3)
        asmno_padded = zpad_digits(asmno_raw, 2)

        if level_int == 1 and partno_padded_existing in ("000", ""):
            desc_key = norm_key(desc_raw)
            if desc_key and asmno_padded:
                composite = f"{as_text(code_raw).upper()}::{desc_key}"
                assembly_index[composite] = (r, asmno_padded)
        elif asmno_padded:
            if partno_padded_existing:
                part_index[(asmno_padded, partno_padded_existing)] = r
            pd_key = norm_key(partdesc_raw)
            if pd_key:
                part_index.setdefault((asmno_padded, "desc:" + pd_key), r)

    return SheetCursor(
        sheet_name=sheet_name, ws=ws, idx=idx, header_bottom=header_bottom,
        area_row=area_row, template_row=template_row, available=available,
        assembly_index=assembly_index, part_index=part_index,
        next_assembly_no=max_assembly_no + 1,
    )


def allocate_row(cursor: SheetCursor) -> int:
    """Reuse a pre-formatted blank row if one exists; otherwise insert a new
    one directly above the Area Total row (pushing it down by one)."""
    if cursor.available:
        return cursor.available.popleft()
    row = cursor.area_row
    cursor.ws.insert_rows(row)
    copy_row_style(cursor.ws, cursor.template_row, row, 1, cursor.ws.max_column)
    cursor.area_row += 1
    return row


def _write_identity(cursor: SheetCursor, row: int, system_code: str, system_name: str):
    idx = cursor.idx
    ws = cursor.ws
    if "vehicle_system" in idx:
        ws.cell(row=row, column=idx["vehicle_system"], value=system_name)
        ws.cell(row=row, column=idx["vehicle_system"] + 1, value=system_code)


def find_or_create_assembly(cursor: SheetCursor, system_code: str, system_name: str,
                             assembly_desc: str, revision_padded: str, qty: float) -> Tuple[int, str, bool]:
    composite = f"{system_code.upper()}::{norm_key(assembly_desc)}"
    hit = cursor.assembly_index.get(composite)
    if hit:
        row, asmno_padded = hit
        is_new = False
    else:
        asmno_padded = f"{cursor.next_assembly_no:02d}"
        cursor.next_assembly_no += 1
        row = allocate_row(cursor)
        cursor.assembly_index[composite] = (row, asmno_padded)
        is_new = True

    idx, ws = cursor.idx, cursor.ws
    ws.cell(row=row, column=idx["assembly_no"], value=asmno_padded)
    ws.cell(row=row, column=idx["level"], value=1)
    ws.cell(row=row, column=idx["part_no"], value="000")
    ws.cell(row=row, column=idx["assembly_desc"], value=assembly_desc)
    if "part_desc" in idx and is_new:
        ws.cell(row=row, column=idx["part_desc"], value=None)
    if revision_padded and "revision" in idx:
        ws.cell(row=row, column=idx["revision"], value=revision_padded)
    if "qty_per_system" in idx:
        ws.cell(row=row, column=idx["qty_per_system"], value=float(qty) if qty else 1.0)
    _write_identity(cursor, row, system_code, system_name)
    return row, asmno_padded, is_new


def find_or_create_part(cursor: SheetCursor, system_code: str, system_name: str, asmno_padded: str,
                         part_no_padded: str, part_desc: Optional[str], revision_padded: str) -> Tuple[int, bool]:
    key = (asmno_padded, part_no_padded)
    row = cursor.part_index.get(key)
    if row is None and part_desc:
        row = cursor.part_index.get((asmno_padded, "desc:" + norm_key(part_desc)))
    is_new = row is None
    if row is None:
        row = allocate_row(cursor)

    cursor.part_index[key] = row
    if part_desc:
        cursor.part_index[(asmno_padded, "desc:" + norm_key(part_desc))] = row

    idx, ws = cursor.idx, cursor.ws
    ws.cell(row=row, column=idx["assembly_no"], value=asmno_padded)
    ws.cell(row=row, column=idx["level"], value=2)
    ws.cell(row=row, column=idx["part_no"], value=part_no_padded)
    if "assembly_desc" in idx and is_new:
        ws.cell(row=row, column=idx["assembly_desc"], value=None)
    if "part_desc" in idx:
        ws.cell(row=row, column=idx["part_desc"], value=part_desc)
    if revision_padded and "revision" in idx:
        ws.cell(row=row, column=idx["revision"], value=revision_padded)
    _write_identity(cursor, row, system_code, system_name)
    return row, is_new


def write_costs(cursor: SheetCursor, row: int, material, process, fastener, tooling, qty):
    idx, ws = cursor.idx, cursor.ws
    if "material" in idx and material is not None:
        ws.cell(row=row, column=idx["material"], value=float(material))
    if "process" in idx and process is not None:
        ws.cell(row=row, column=idx["process"], value=float(process))
    if "fastener" in idx and fastener is not None:
        ws.cell(row=row, column=idx["fastener"], value=float(fastener))
    if "tooling" in idx and tooling is not None:
        ws.cell(row=row, column=idx["tooling"], value=float(tooling))
    if "qty_per_system" in idx and qty is not None:
        ws.cell(row=row, column=idx["qty_per_system"], value=float(qty))
    # Total / Extended Cost / Assembly-Part Number are recomputed for the
    # WHOLE sheet in finalize_sheet(), so every row (touched this run or not)
    # stays internally consistent.


# ---------- per-sheet finalize: normalize Total/Extended/APN, recompute Area Total ----------

def finalize_sheet(ws, idx: Dict[str, int], header_bottom: int, area_row: int,
                    entry_no: str, year2: str) -> Dict[str, float]:
    if "line_no" in idx:
        n = 1
        for r in range(header_bottom + 1, area_row):
            ws.cell(row=r, column=idx["line_no"], value=n)
            n += 1

    short_code_col = idx["vehicle_system"] + 1 if "vehicle_system" in idx else None
    totals = {"material": 0.0, "process": 0.0, "fastener": 0.0, "tooling": 0.0, "total": 0.0, "extended_cost": 0.0}

    for r in range(header_bottom + 1, area_row):
        mat = _cell_float(ws, r, idx.get("material"))
        proc = _cell_float(ws, r, idx.get("process"))
        fast = _cell_float(ws, r, idx.get("fastener"))
        tool = _cell_float(ws, r, idx.get("tooling"))
        row_total = round(mat + proc + fast + tool, 2)

        qty = _cell_float(ws, r, idx.get("qty_per_system"))
        qty = qty if qty else 1.0
        row_extended = round(row_total * qty, 2)

        if "total" in idx:
            ws.cell(row=r, column=idx["total"], value=row_total)
        if "extended_cost" in idx:
            ws.cell(row=r, column=idx["extended_cost"], value=row_extended)

        if "asm_part_number" in idx:
            system_code = as_text(ws.cell(row=r, column=short_code_col).value) if short_code_col else ""
            asm_no = as_text(ws.cell(row=r, column=idx["assembly_no"]).value) if "assembly_no" in idx else ""
            level = as_text(ws.cell(row=r, column=idx["level"]).value) if "level" in idx else ""
            part_no = as_text(ws.cell(row=r, column=idx["part_no"]).value) if "part_no" in idx else ""
            revision = as_text(ws.cell(row=r, column=idx["revision"]).value) if "revision" in idx else ""
            apn = compute_apn(entry_no, year2, system_code, asm_no, level, part_no, revision)
            ws.cell(row=r, column=idx["asm_part_number"], value=apn or None)

        totals["material"] += mat
        totals["process"] += proc
        totals["fastener"] += fast
        totals["tooling"] += tool
        totals["total"] += row_total
        totals["extended_cost"] += row_extended

    for key in list(totals.keys()):
        totals[key] = round(totals[key], 2)
        if key in idx:
            ws.cell(row=area_row, column=idx[key], value=totals[key])

    return totals


def rebuild_cost_summary(wb, system_totals: Dict[str, Dict[str, float]]) -> Optional[str]:
    cs_name = next((n for n in wb.sheetnames if n.strip().lower() == "cost summary"), None)
    if not cs_name:
        return "No 'Cost Summary' sheet found in the workbook — skipped rebuilding it."
    ws = wb[cs_name]
    layout = bom_probe.map_cost_summary(ws)
    if not layout:
        return "Could not detect the 'Cost Summary' sheet's layout — skipped rebuilding it."

    code_col = layout["code_col"]
    value_cols = layout["value_cols"]
    header_row = layout["header_row"]

    grand = {"material": 0.0, "process": 0.0, "fastener": 0.0, "tooling": 0.0, "total": 0.0}
    total_row = None
    scan_end = min(ws.max_row, header_row + 40)

    for r in range(header_row + 1, scan_end + 1):
        code = as_text(ws.cell(row=r, column=code_col).value).strip().upper()
        row_text = " ".join(norm(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1))
        if "total vehicle" in row_text:
            total_row = r
            continue
        totals = system_totals.get(code)
        if not totals:
            continue
        if "material" in value_cols:
            ws.cell(row=r, column=value_cols["material"], value=totals["material"])
        if "process" in value_cols:
            ws.cell(row=r, column=value_cols["process"], value=totals["process"])
        if "fastener" in value_cols:
            ws.cell(row=r, column=value_cols["fastener"], value=totals["fastener"])
        if "tooling" in value_cols:
            ws.cell(row=r, column=value_cols["tooling"], value=totals["tooling"])
        if "total" in value_cols:
            # Cost Summary's "Total" column is each system's Extended Cost
            # (cost x qty across the whole vehicle), not its plain Total.
            ws.cell(row=r, column=value_cols["total"], value=totals["extended_cost"])
        grand["material"] += totals["material"]
        grand["process"] += totals["process"]
        grand["fastener"] += totals["fastener"]
        grand["tooling"] += totals["tooling"]
        grand["total"] += totals["extended_cost"]

    if total_row:
        for key in ("material", "process", "fastener", "tooling", "total"):
            if key in value_cols:
                ws.cell(row=total_row, column=value_cols[key], value=round(grand[key], 2))
    return None


# ---------- per-source-file processing ----------

def process_source_file(wb, directory: SystemDirectory, src_path: Path,
                         cursors: Dict[str, SheetCursor], bom_path: Path,
                         part_numbers: Optional[List[int]] = None) -> AssemblyRunResult:
    label = src_path.name
    meta = AssemblyMetaReader(src_path).read()
    asm = AssemblyExtractor(src_path).extract()

    assembly_desc = clean_text(meta.assembly)
    if not assembly_desc:
        raise ValueError(f"the Assembly sheet's 'Assembly' field is blank — cannot identify this assembly")

    route, route_warnings = directory.resolve(meta.system or "", label)
    issues = [w for w in route_warnings] + [f"{label}: {m}" for m in asm.issues]

    cursor = cursors.get(route.sheet_name)
    if cursor is None:
        cursor = open_cursor(wb, bom_path, route.sheet_name)
        cursors[route.sheet_name] = cursor

    asm_revision_padded = zpad_digits(asm.revision, 2)
    asm_qty = meta.qty if meta.qty else 1.0

    asm_row, asmno_padded, asm_is_new = find_or_create_assembly(
        cursor, route.code, route.name, assembly_desc, asm_revision_padded, asm_qty
    )
    write_costs(cursor, asm_row, asm.parts, asm.process, asm.fastener, asm.tooling, asm_qty)

    all_part_numbers = WorkbookExtractor(src_path).list_part_numbers()
    target_parts = part_numbers if part_numbers else all_part_numbers

    inserted = updated = 0
    parts_total = 0.0
    pe = PartExtractor(src_path)
    for n in target_parts:
        if n not in all_part_numbers:
            issues.append(f"{label}: requested Part {n} not found in this workbook — skipped.")
            continue
        part = pe.extract(n)
        issues.extend(f"{label}: {m}" for m in part.issues)

        part_no_padded = zpad_digits(part.part_no_text or str(n), 3)
        part_revision_padded = zpad_digits(part.revision, 2)
        part_qty = part.qty if part.qty else 1.0

        part_row, part_is_new = find_or_create_part(
            cursor, route.code, route.name, asmno_padded, part_no_padded, part.part_desc, part_revision_padded
        )
        write_costs(cursor, part_row, part.material, part.process, part.fastener, part.tooling, part_qty)

        if part_is_new:
            inserted += 1
        else:
            updated += 1
        parts_total += (part.total or 0.0)

    return AssemblyRunResult(
        source_file=label,
        system_code=route.code,
        system_name=route.name,
        sheet_name=route.sheet_name,
        assembly_desc=assembly_desc,
        assembly_no=asmno_padded,
        assembly_is_new=asm_is_new,
        parts_inserted=inserted,
        parts_updated=updated,
        assembly_total=asm.total or 0.0,
        parts_total=round(parts_total, 2),
        issues=issues,
    )


# ---------- public batch API ----------

def process_many(src_paths: List[Path], bom_path: Path, out_path: Path,
                  part_numbers: Optional[List[int]] = None) -> RunReport:
    """
    Upsert every source Assembly_Cost workbook in `src_paths` into `bom_path`,
    recompute every total, and save the result to `out_path` (never mutates
    `bom_path` in place). Returns a RunReport describing what happened.
    """
    if not src_paths:
        raise ValueError("No source files given.")
    bom_path = Path(bom_path)
    if not bom_path.exists():
        raise FileNotFoundError(bom_path)

    wb = load_workbook(bom_path)
    directory = SystemDirectory(wb)
    entry_no, year2, const_issues = read_vehicle_constants(wb)

    report = RunReport(issues=list(const_issues))
    cursors: Dict[str, SheetCursor] = {}

    for raw in src_paths:
        src = Path(raw)
        try:
            if not src.exists():
                raise FileNotFoundError(src)
            result = process_source_file(wb, directory, src, cursors, bom_path, part_numbers)
            report.assemblies.append(result)
            report.issues.extend(result.issues)
        except Exception as e:
            report.issues.append(f"{src.name}: FAILED — {e}")

    if directory.is_single_sheet:
        # Vanilla single-tab template: still normalize the one shared sheet,
        # but per-system Cost Summary rebuild assumes one sheet per system
        # (see module docstring), so it's skipped here with a clear note.
        cursor = cursors.get(directory.single_sheet_name)
        if cursor is not None:
            finalize_sheet(cursor.ws, cursor.idx, cursor.header_bottom, cursor.area_row, entry_no, year2)
        report.issues.append(
            "This BOM uses a single shared 'BOM' sheet rather than one tab per vehicle system, "
            "so the Cost Summary sheet was not automatically rebuilt — update it manually."
        )
    else:
        system_totals: Dict[str, Dict[str, float]] = {}
        for route in directory.all_routes():
            cursor = cursors.get(route.sheet_name)
            if cursor is not None:
                ws, idx, header_bottom, area_row = cursor.ws, cursor.idx, cursor.header_bottom, cursor.area_row
            else:
                _sheet, row1, row2, cmap = probe_bom(bom_path, sheet_name=route.sheet_name, wb=wb)
                idx = {k: column_index_from_string(v["col"]) for k, v in cmap.items()}
                ws = wb[route.sheet_name]
                header_bottom = row2 if row2 else row1
                area_row = find_area_total_row(ws) or (ws.max_row + 1)

            totals = finalize_sheet(ws, idx, header_bottom, area_row, entry_no, year2)
            system_totals[route.code] = totals
            report.system_summaries.append(SystemSummary(
                code=route.code, name=route.name, sheet_name=route.sheet_name,
                material=totals["material"], process=totals["process"],
                fastener=totals["fastener"], tooling=totals["tooling"],
                extended=totals["extended_cost"],
            ))

        cs_issue = rebuild_cost_summary(wb, system_totals)
        if cs_issue:
            report.issues.append(cs_issue)

    out_path = Path(out_path)
    wb.save(out_path)
    return report


def export_report_csv(report: RunReport, csv_path: Path) -> None:
    csv_path = Path(csv_path)
    with open(csv_path, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow([
            "record_type", "source_file", "system_code", "system_name", "sheet_name",
            "assembly_no", "assembly_desc", "is_new", "parts_inserted", "parts_updated",
            "assembly_total", "parts_total", "material", "process", "fastener", "tooling",
            "extended_total",
        ])
        for a in report.assemblies:
            writer.writerow([
                "assembly", a.source_file, a.system_code, a.system_name, a.sheet_name,
                a.assembly_no, a.assembly_desc, a.assembly_is_new, a.parts_inserted, a.parts_updated,
                a.assembly_total, a.parts_total, "", "", "", "", "",
            ])
        for s in report.system_summaries:
            writer.writerow([
                "system_summary", "", s.code, s.name, s.sheet_name,
                "", "", "", "", "", "", "", s.material, s.process, s.fastener, s.tooling, s.extended,
            ])
        writer.writerow(["grand_total", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", report.grand_total])


# ---------- backward-compatible single-file wrappers (used by existing CLIs) ----------

def upsert_assembly_and_part(src_path: Path, bom_path: Path, out_path: Path,
                              part_number: int, default_level: Optional[str] = None) -> RunReport:
    if default_level is not None:
        print("Note: 'level' is no longer used — Level is now derived automatically (1=assembly, 2=part).")
    return process_many([Path(src_path)], Path(bom_path), Path(out_path), part_numbers=[part_number])

def upsert_assembly_and_all_parts(src_path: Path, bom_path: Path, out_path: Path,
                                   default_level: Optional[str] = None) -> RunReport:
    if default_level is not None:
        print("Note: 'level' is no longer used — Level is now derived automatically (1=assembly, 2=part).")
    return process_many([Path(src_path)], Path(bom_path), Path(out_path))
