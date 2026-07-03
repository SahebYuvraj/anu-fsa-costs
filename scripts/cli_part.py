# cli_part.py
import argparse
import sys
from pathlib import Path
# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.part_extractor import PartExtractor

def main():
    ap = argparse.ArgumentParser(description="Extract subtotals for ONE Part sheet using OOP extractor.")
    ap.add_argument("--file", required=True, help="Path to source workbook (.xlsx)")
    ap.add_argument("--part", required=True, type=int, help="Part number, e.g. 1")
    args = ap.parse_args()

    extractor = PartExtractor(Path(args.file))
    totals = extractor.extract(args.part)

    print(f"Sheet   : {totals.sheet}")
    print(f"Material: {totals.material if totals.material is not None else 'NOT FOUND'}")
    print(f"Process : {totals.process if totals.process is not None else 'NOT FOUND'}")
    print(f"Fastener: {totals.fastener if totals.fastener is not None else 'NOT FOUND'}")
    print(f"Tooling : {totals.tooling if totals.tooling is not None else 'NOT FOUND'}")

if __name__ == "__main__":
    main()
