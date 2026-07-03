# cli_asm_only.py
import argparse
import sys
from pathlib import Path
# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.assembly_extractor import AssemblyExtractor

def main():
    ap = argparse.ArgumentParser(description="Print assembly (Parts/Process/Fastener/Tooling) subtotals.")
    ap.add_argument("--file", required=True, help="Path to source workbook (.xlsx)")
    args = ap.parse_args()

    asm = AssemblyExtractor(Path(args.file)).extract()
    print(f"Sheet   : {asm.sheet}")
    print(f"Parts   : {asm.parts}")
    print(f"Process : {asm.process}")
    print(f"Fastener: {asm.fastener}")
    print(f"Tooling : {asm.tooling}")
    print(f"Revision: {asm.revision}")

if __name__ == "__main__":
    main()
