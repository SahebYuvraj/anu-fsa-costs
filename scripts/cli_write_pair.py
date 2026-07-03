# cli_write_pair.py
import argparse
import sys
from pathlib import Path
# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.bom_writer import upsert_assembly_and_part

def main():
    ap = argparse.ArgumentParser(description="Insert/update assembly row (000) + one part row under it.")
    ap.add_argument("--src", required=True, help="Path to source workbook (Assembly+Part sheets)")
    ap.add_argument("--bom", required=True, help="Path to Cost_Report_BOM_automated.xlsx")
    ap.add_argument("--part", required=True, type=int, help="Part number to insert under the assembly (e.g., 1)")
    ap.add_argument("--out", default="BOM_out.xlsx", help="Output path (a copy will be written)")
    ap.add_argument("--level", default="10", help="Default Level to use if we can’t infer one (e.g., 10)")
    args = ap.parse_args()

    upsert_assembly_and_part(Path(args.src), Path(args.bom), Path(args.out), args.part, args.level)
    print(f"✅ Wrote assembly (000) + part {args.part} into {args.out}")

if __name__ == "__main__":
    main()
