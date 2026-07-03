#!/usr/bin/env python3
"""
Bulk writer: process an entire source workbook.

Usage examples:
  # process every "Part N" sheet in the source, write into a new BOM file
  python scripts/cli_bulk.py --src "OLD Assembly_Cost_Pedal_Box.xlsx" \
                     --bom "Cost_Report_BOM_automated.xlsx" \
                     --out "BOM_out.xlsx" \
                     --level 11

  # process only specific parts (comma/space separated)
  python scripts/cli_bulk.py --src "OLD Assembly_Cost_Pedal_Box.xlsx" \
                     --bom "BOM_out.xlsx" --out "BOM_out.xlsx" \
                     --parts 1,12,3 --level 11
"""
import argparse
import sys
import re
from pathlib import Path
from typing import List
from openpyxl import load_workbook

# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.bom_writer import upsert_assembly_and_part

PART_NAME_RE = re.compile(r"\bpart\b\s*0*(\d+)\b", re.I)

def discover_part_numbers(src_path: Path) -> List[int]:
    """Find all 'Part N' sheet names and return sorted unique integers."""
    if not src_path.exists():
        raise FileNotFoundError(src_path)
    wb = load_workbook(src_path, read_only=True, data_only=True)
    nums = []
    for name in wb.sheetnames:
        m = PART_NAME_RE.search(name)
        if m:
            nums.append(int(m.group(1)))
    return sorted(set(nums))

def parse_parts_arg(s: str) -> List[int]:
    # supports "1,12,3" or "1 12 3"
    raw = re.split(r"[,\s]+", s.strip())
    nums = []
    for tok in raw:
        if tok:
            nums.append(int(tok))
    return sorted(set(nums))

def main():
    ap = argparse.ArgumentParser(description="Bulk insert/update all parts from a source workbook.")
    ap.add_argument("--src", required=True, help="Path to source workbook (Assembly + Part sheets)")
    ap.add_argument("--bom", required=True, help="Path to BOM template or current BOM")
    ap.add_argument("--out", required=True, help="Path to output BOM (can be same as --bom)")
    ap.add_argument("--level", default="10", help="Default Level if we can't infer it (e.g., 10 or 11)")
    ap.add_argument("--parts", default="", help="Optional: subset of parts to process, e.g. '1,12,3'")
    args = ap.parse_args()

    src = Path(args.src)
    bom = Path(args.bom)
    out = Path(args.out)

    if args.parts.strip():
        parts = parse_parts_arg(args.parts)
    else:
        parts = discover_part_numbers(src)

    if not parts:
        raise SystemExit("No 'Part N' sheets found. Check your source file.")

    print(f"== BULK WRITE ==")
    print(f"Source : {src}")
    print(f"BOM in : {bom}")
    print(f"BOM out: {out}")
    print(f"Level  : {args.level}")
    print(f"Parts  : {parts}")

    # Process in ascending order.
    for i, p in enumerate(parts):
        # First pass reads from --bom and writes to --out; subsequent passes read & write to --out.
        bom_in = bom if i == 0 else out
        bom_out = out

        print(f" -> Writing Part {p} ...")
        upsert_assembly_and_part(src, bom_in, bom_out, p, args.level)

    print("✅ Bulk write complete.")

if __name__ == "__main__":
    main()
