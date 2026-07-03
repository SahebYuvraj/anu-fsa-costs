# cli_all_parts.py
import argparse
import sys
from pathlib import Path

# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.workbook_extractor import WorkbookExtractor

def fmt_num(v):
    return f"{v:.2f}" if isinstance(v, (int, float, float)) else (v if v is not None else "")

def main():
    ap = argparse.ArgumentParser(description="Read System/Assembly metadata and ALL Part subtotals (read-only).")
    ap.add_argument("--file", required=True, help="Path to source workbook (.xlsx)")
    args = ap.parse_args()

    wb = WorkbookExtractor(Path(args.file))

    meta = wb.read_meta()
    parts = wb.list_part_numbers()
    totals = wb.extract_all_parts(parts)

    # Header
    print("== META ==")
    print(f"System  : {meta.system}")
    print(f"Assembly: {meta.assembly}")
    print()
    print("== PART SUBTOTALS ==")
    print(f"{'Part':>4} | {'Material':>10} | {'Process':>10} | {'Fastener':>10} | {'Tooling':>10} | {'Total':>10}")
    print("-" * 66)
    for t in totals:
        total = 0.0
        nums = []
        for k in ("material","process","fastener","tooling"):
            v = getattr(t, k)
            nums.append(v)
            if isinstance(v, (int, float)): total += float(v)
        mat, proc, fast, tool = [fmt_num(v) for v in nums]
        print(f"{t.part_number:>4} | {mat:>10} | {proc:>10} | {fast:>10} | {tool:>10} | {fmt_num(total):>10}")

if __name__ == "__main__":
    main()
