# cli_meta.py
import argparse
import sys
from pathlib import Path
# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.meta_reader import AssemblyMetaReader

def main():
    ap = argparse.ArgumentParser(description="Read System/Assembly metadata from the Assembly sheet.")
    ap.add_argument("--file", required=True, help="Path to source workbook (.xlsx)")
    args = ap.parse_args()

    reader = AssemblyMetaReader(Path(args.file))
    meta = reader.read()

    print("== Assembly metadata ==")
    for k, v in meta.as_dict().items():
        print(f"{k:10}: {v}")

if __name__ == "__main__":
    main()
