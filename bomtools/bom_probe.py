# bom_probe.py
# Read-only probe for a 2-row header BOM. Maps many columns, shows the exact header
# names we matched, and previews computed APN (e.g., BR10-017) for the first few rows.

import re
from pathlib import Path
from typing import Dict, Optional, Tuple, List
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

# ---------- helpers ----------
_punc = re.compile(r"[^a-z0-9]+", re.I)
def norm(s: object) -> str:
    if s is None: return ""
    return _punc.sub(" ", str(s).strip().lower()).strip()

def as_text(v) -> str:
    return "" if v is None else str(v).strip()

SCAN_TOP_ROWS = 10
SCAN_LEFT_COLS = 120
PREVIEW_ROWS = 5  # how many body rows to preview

# ---------- header aliases ----------
# Top header row (row 1)
TOP_HEADER_ALIASES: Dict[str, list[str]] = {
    "line_no":         ["line no", "line number", "line"],
    "vehicle_system":  ["vehicle system", "system"],    # we’ll also expose 'system'
    "assembly_no":     ["assembly no", "asm no", "asm. no.", "assembly number"],  # holds BR/DR/etc in your file
    "level":           ["level"],                       # two-digit assembly number like 10
    "part_no":         ["part no", "part no.", "part number", "part"],  # preferred ID for 'part'
    "revision":        ["revision", "rev", "rev."],
    "asm_part_number": ["assembly/part number", "assembly part number"],
    "assembly_desc":   ["assembly description", "assembly", "sub assembly", "sub-assembly", "subassembly"],
    "part_desc":       ["part description", "description"],
    "qty_per_system":  ["qty per assembly system", "qty per assembly", "qty per system"],
    "extended_cost":   ["extended cost", "extended", "ext cost"],
    "cost_table_page": ["cost table page", "page"],
    "costdata":        ["cost data"],  # merged header over K:O
}

# Cost subheader row (row 2)
COST_SUB_ALIASES: Dict[str, list[str]] = {
    "material": ["material", "materials", "material cost", "material subtotal", "mat cost"],
    "process":  ["process", "process cost", "machining", "labour", "labor"],
    "fastener": ["fastener", "fasteners", "fastener cost"],
    "tooling":  ["tooling", "tool", "tools", "tooling cost"],
    "total":    ["total", "grand total", "overall total", "sum"],
}

# ---------- row discovery ----------
def find_top_header_row(ws) -> Optional[int]:
    best_row, best_hits = None, -1
    for r in range(1, min(ws.max_row, SCAN_TOP_ROWS) + 1):
        hits = 0
        for c in range(1, min(ws.max_column, SCAN_LEFT_COLS) + 1):
            t = norm(ws.cell(row=r, column=c).value)
            if not t: continue
            for aliases in TOP_HEADER_ALIASES.values():
                if t in aliases:
                    hits += 1
                    break
        if hits > best_hits:
            best_row, best_hits = r, hits
    return best_row

def find_cost_subheader_row(ws, start_row: int) -> Optional[int]:
    end_row = min(ws.max_row, start_row + 3)
    for r in range(start_row + 1, end_row + 1):
        seen = set()
        for c in range(1, min(ws.max_column, SCAN_LEFT_COLS) + 1):
            t = norm(ws.cell(row=r, column=c).value)
            if not t: continue
            for canon, aliases in COST_SUB_ALIASES.items():
                if t in aliases:
                    seen.add(canon)
        if len(seen) >= 3:
            return r
    return None

# ---------- column mapping ----------
def map_top_columns(ws, row1: int) -> Dict[str, Dict[str, str]]:
    """
    Return {canon: {'col': 'E', 'label': 'Part No.'}, ...}
    Also expose 'system' as alias of 'vehicle_system'; 'part' as alias of 'part_no'.
    """
    found: Dict[str, Dict[str, str]] = {}
    part_candidates = {}  # choose Part No over Assembly/Part Number when both exist

    for c in range(1, min(ws.max_column, SCAN_LEFT_COLS) + 1):
        col_letter = get_column_letter(c)
        raw = ws.cell(row=row1, column=c).value
        t = norm(raw)
        if not t:
            continue

        for canon, aliases in TOP_HEADER_ALIASES.items():
            if t in aliases:
                if canon == "part_no":
                    part_candidates["part_no"] = (col_letter, as_text(raw))
                elif canon == "asm_part_number":
                    part_candidates["asm_part_number"] = (col_letter, as_text(raw))
                    # Also keep it addressable under its own name (previously
                    # this column was only reachable as a part_no fallback,
                    # so nothing could ever recompute the APN formula in it).
                    found.setdefault(canon, {"col": col_letter, "label": as_text(raw)})
                else:
                    found.setdefault(canon, {"col": col_letter, "label": as_text(raw)})

    # resolve preferred part column
    if "part_no" in part_candidates:
        col, label = part_candidates["part_no"]
        found["part_no"] = {"col": col, "label": label}
    elif "asm_part_number" in part_candidates:
        col, label = part_candidates["asm_part_number"]
        found["part_no"] = {"col": col, "label": label}

    # back-compat aliases
    if "vehicle_system" in found:
        found["system"] = found["vehicle_system"].copy()
    if "part_no" in found:
        found["part"] = found["part_no"].copy()

    return found

def map_cost_columns(ws, row2: int) -> Dict[str, Dict[str, str]]:
    found: Dict[str, Dict[str, str]] = {}
    for c in range(1, min(ws.max_column, SCAN_LEFT_COLS) + 1):
        raw = ws.cell(row=row2, column=c).value
        t = norm(raw)
        if not t:
            continue
        for canon, aliases in COST_SUB_ALIASES.items():
            if canon not in found and t in aliases:
                found[canon] = {"col": get_column_letter(c), "label": as_text(raw)}
                break
    return found

# ---------- APN helper ----------
def pad_digits(val, width_default: int) -> str:
    s = as_text(val)
    # If already looks like zero-padded digits, keep length; else use default
    digits = re.sub(r"\D", "", s)
    if digits == "":
        return s
    width = max(len(digits), width_default)
    return digits.zfill(width)

def compute_apn(row_vals: Dict[str, str]) -> str:
    """
    APN = <Assembly No. code> + <Level (2-digit)> + '-' + <Part No. (3-digit)>
    Falls back gracefully if any piece is missing.
    """
    sys_code = as_text(row_vals.get("assembly_no", ""))  # in your sheet this is 'BR'/'DR'
    level    = pad_digits(row_vals.get("level", ""), 2)
    part_no  = pad_digits(row_vals.get("part_no", ""), 3)
    if sys_code and level and part_no:
        return f"{sys_code}{level}-{part_no}"
    return ""

# ---------- public probe ----------
def _probe_sheet(ws) -> Tuple[Optional[int], Optional[int], Dict[str, Dict[str, str]]]:
    row1 = find_top_header_row(ws)
    if not row1:
        return None, None, {}
    top_map = map_top_columns(ws, row1)
    row2 = find_cost_subheader_row(ws, row1)
    cost_map = map_cost_columns(ws, row2) if row2 else {}
    return row1, row2, {**top_map, **cost_map}

def probe_bom(xlsx_path: Path, sheet_name: Optional[str] = None,
               wb=None) -> Tuple[str, int, Optional[int], Dict[str, Dict[str, str]]]:
    """
    Locate the header rows + column map for a BOM workbook.

    If `sheet_name` is given, map THAT sheet directly (this is what lets a
    multi-tab workbook like "BR - BOM" / "SU - BOM" / ... be routed
    correctly instead of always falling back to whichever sheet happens to
    score highest). If omitted, auto-detect the single best-scoring sheet
    (useful for the single-tab official template, which has just one "BOM"
    sheet for every system).

    Pass an already-open `wb` to avoid re-reading the file from disk when
    probing several sheets of the same workbook in a row.
    """
    if wb is None:
        if not xlsx_path.exists():
            raise FileNotFoundError(xlsx_path)
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)

    if sheet_name is not None:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in {xlsx_path}")
        row1, row2, cmap = _probe_sheet(wb[sheet_name])
        if not row1:
            raise SystemExit(f"No suitable header row found in sheet '{sheet_name}'.")
        return sheet_name, row1, row2, cmap

    best = None  # (sheet, row1, row2, colmap, score)
    for name in wb.sheetnames:
        row1, row2, cmap = _probe_sheet(wb[name])
        if not row1:
            continue
        score = len(cmap)
        if best is None or score > best[4]:
            best = (name, row1, row2, cmap, score)

    if not best:
        raise SystemExit("No suitable header rows found in BOM.")
    sheet, row1, row2, cmap, _ = best
    return sheet, row1, row2, cmap

# ---------- system (vehicle-system) directory ----------
SYSTEM_SHEET_RE = re.compile(r"^\s*([A-Za-z0-9]{2,5})\s*-\s*BOM\s*$", re.I)
_CODE_RE = re.compile(r"^[A-Z]{2,5}$")

def list_system_sheets(wb) -> Dict[str, str]:
    """Map short system code -> sheet name, for sheets named like 'BR - BOM'."""
    out: Dict[str, str] = {}
    for name in wb.sheetnames:
        m = SYSTEM_SHEET_RE.match(name)
        if m:
            out[m.group(1).upper()] = name
    return out

COST_SUMMARY_VALUE_ALIASES: Dict[str, list[str]] = {
    "material": ["materials", "material"],
    "process":  ["processes", "process"],
    "fastener": ["fasteners", "fastener"],
    "tooling":  ["tooling", "tools"],
    "total":    ["total", "totals"],
}

def map_cost_summary(ws) -> Optional[Dict]:
    """
    Locate the Cost Summary sheet's header row and columns: the short-code
    column (under the 'Vehicle System' header, full name is the column right
    after it) plus one value column each for material/process/fastener/
    tooling/total. Returns None if this sheet doesn't look like Cost Summary.
    """
    max_r = min(ws.max_row, 40)
    max_c = min(ws.max_column, 20)
    for r in range(1, max_r + 1):
        code_col = None
        value_cols: Dict[str, int] = {}
        for c in range(1, max_c + 1):
            t = norm(ws.cell(row=r, column=c).value)
            if not t:
                continue
            if t == "vehicle system":
                code_col = c
                continue
            for canon, aliases in COST_SUMMARY_VALUE_ALIASES.items():
                if t in aliases and canon not in value_cols:
                    value_cols[canon] = c
        if code_col is not None and len(value_cols) >= 3:
            return {"header_row": r, "code_col": code_col, "name_col": code_col + 1, "value_cols": value_cols}
    return None

def read_cost_summary_directory(wb) -> Dict[str, str]:
    """
    Read the code -> full system name mapping from the 'Cost Summary' sheet,
    e.g. row ['BR', 'Brake System', ...] -> {'BR': 'Brake System'}.
    Returns {} if there's no such sheet or no rows match the pattern.
    """
    sheet_name = next((n for n in wb.sheetnames if norm(n) == "cost summary"), None)
    if not sheet_name:
        return {}
    ws = wb[sheet_name]
    out: Dict[str, str] = {}
    max_r = min(ws.max_row, 60)
    max_c = min(ws.max_column, 20)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            raw = ws.cell(row=r, column=c).value
            code = as_text(raw).strip().upper()
            if not _CODE_RE.match(code):
                continue
            neighbor = ws.cell(row=r, column=c + 1).value if c + 1 <= max_c else None
            name = as_text(neighbor).strip()
            if name and not _CODE_RE.match(name.upper()) and len(name) > len(code):
                out.setdefault(code, name)
    return out

# ---------- CLI ----------
def main():
    import argparse
    ap = argparse.ArgumentParser(description="Probe BOM (2-row header), map columns & preview APN.")
    ap.add_argument("--file", required=True, help="Path to Cost_Report_BOM_automated.xlsx")
    ap.add_argument("--preview", type=int, default=5, help="How many body rows to preview")
    args = ap.parse_args()

    sheet, row1, row2, cmap = probe_bom(Path(args.file))

    # Pretty print mappings with actual header labels
    wanted = [
        "vehicle_system","assembly_no","level","part_no","revision",
        "asm_part_number","assembly_desc","part_desc",
        "material","process","fastener","tooling","total",
        "qty_per_system","extended_cost","cost_table_page",
    ]

    print("== BOM PROBE RESULT ==")
    print(f"Sheet            : {sheet}")
    print(f"Top header row   : {row1}")
    print(f"Cost subheader   : {row2 if row2 else 'NOT FOUND'}")
    print("\nColumns (canonical -> column letter | header text):")
    for k in wanted:
        meta = cmap.get(k, None)
        if meta:
            print(f"  {k:<16} -> {meta['col']:<3} | {meta['label']}")
        else:
            print(f"  {k:<16} -> NOT FOUND")

    # Preview a few data rows (read-only)
    if row2 is None:
        data_start = row1 + 1
    else:
        data_start = row2 + 1

    # Build column index map for fast access
    idx: Dict[str, int] = {}
    for k, meta in cmap.items():
        idx[k] = column_index_from_string(meta["col"])

    print("\n== PREVIEW (first rows) ==")
    print("Row | SystemCode | Level | PartNo | APN       | Assembly Description | Part Description | Mat | Proc | Fast | Tool | Total")
    print("-" * 120)
    wb = load_workbook(Path(args.file), read_only=True, data_only=True)
    ws = wb[sheet]

    shown = 0
    r = data_start
    max_r = ws.max_row
    while r <= max_r and shown < max(args.preview, PREVIEW_ROWS):
        # pull fields if columns exist
        def val(key): 
            return as_text(ws.cell(row=r, column=idx[key]).value) if key in idx else ""

        # light heuristic: show rows that have at least a system code or assembly desc or part desc
        sys_code = val("assembly_no")
        lvl      = val("level")
        pno      = val("part_no")
        asm_d    = val("assembly_desc")
        part_d   = val("part_desc")

        if any([sys_code, asm_d, part_d, pno, lvl]):
            apn = compute_apn({"assembly_no": sys_code, "level": lvl, "part_no": pno})
            mat = val("material"); pro = val("process"); fas = val("fastener"); too = val("tooling"); tot = val("total")
            print(f"{r:>3} | {sys_code:<10} | {lvl:<5} | {pno:<6} | {apn:<9} | {asm_d:<22} | {part_d:<16} | {mat:<3} | {pro:<4} | {fas:<4} | {too:<4} | {tot:<5}")
            shown += 1
        r += 1

if __name__ == "__main__":
    main()
