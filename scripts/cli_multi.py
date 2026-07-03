#!/usr/bin/env python3
"""
Batch-import any number of Assembly_Cost_*.xlsx source workbooks into a
master FSAE Cost Report BOM in one pass. Each source file is routed to the
correct vehicle-system sheet automatically (from its own "System" field),
so files for different systems (e.g. Brakes, Suspension) can be mixed
freely in one run.

Examples:
  # a handful of files by name
  python scripts/cli_multi.py --src "Assembly_Cost_Anti_Roll_Bar-2.xlsx" --src "OLD Assembly_Cost_Pedal_Box.xlsx" \\
      --bom "Cost_Report_BOM_automated.xlsx" --out "BOM_out.xlsx"

  # everything matching a glob
  python scripts/cli_multi.py --src-glob "Assembly_Cost_*.xlsx" \\
      --bom "Cost_Report_BOM_automated.xlsx" --out "BOM_out.xlsx"

  # restrict to specific parts within a single source file
  python scripts/cli_multi.py --src "Assembly_Cost_Anti_Roll_Bar-2.xlsx" --parts 1,3,5 \\
      --bom "Cost_Report_BOM_automated.xlsx" --out "BOM_out.xlsx"

  # also drop a CSV summary of the run next to the output
  python scripts/cli_multi.py --src-glob "Assembly_Cost_*.xlsx" \\
      --bom "Cost_Report_BOM_automated.xlsx" --out "BOM_out.xlsx" --report-csv "run_summary.csv"
"""
import argparse
import glob
import re
import sys
from pathlib import Path
from typing import List

# Allow running this script directly (python scripts/cli_x.py) without installing
# the package: put the project root (parent of this scripts/ dir) on sys.path.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bomtools.bom_writer import process_many, export_report_csv


def parse_parts_arg(s: str) -> List[int]:
    raw = re.split(r"[,\s]+", s.strip())
    return sorted({int(tok) for tok in raw if tok})


def main():
    ap = argparse.ArgumentParser(
        description="Batch-import one or more Assembly_Cost_*.xlsx source workbooks into a master FSAE BOM.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument("--src", action="append", default=[],
                     help="Path to a source Assembly_Cost workbook. Repeat for multiple files.")
    ap.add_argument("--src-glob", default=None,
                     help="Glob pattern for source workbooks, e.g. 'Assembly_Cost_*.xlsx'.")
    ap.add_argument("--bom", required=True, help="Path to the current master BOM workbook.")
    ap.add_argument("--out", required=True, help="Path to write the updated BOM (never overwrites --bom).")
    ap.add_argument("--parts", default="",
                     help="Optional: restrict to these part numbers (only valid with a single --src), e.g. '1,3,5'.")
    ap.add_argument("--report-csv", default=None, help="Optional path to also write a CSV summary of this run.")
    args = ap.parse_args()

    src_paths: List[Path] = [Path(s) for s in args.src]
    if args.src_glob:
        matched = sorted(Path(p) for p in glob.glob(args.src_glob))
        if not matched:
            raise SystemExit(f"--src-glob '{args.src_glob}' matched no files.")
        src_paths.extend(matched)

    seen = set()
    unique_paths = []
    for p in src_paths:
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            unique_paths.append(p)
    src_paths = unique_paths

    if not src_paths:
        raise SystemExit("No source files given — use --src (repeatable) and/or --src-glob.")

    part_numbers = None
    if args.parts.strip():
        if len(src_paths) > 1:
            raise SystemExit("--parts can only be used with a single --src file.")
        part_numbers = parse_parts_arg(args.parts)

    print("== BATCH BOM IMPORT ==")
    print(f"Sources ({len(src_paths)}):")
    for p in src_paths:
        print(f"  - {p}")
    print(f"BOM in : {args.bom}")
    print(f"BOM out: {args.out}")
    print()

    report = process_many(src_paths, Path(args.bom), Path(args.out), part_numbers=part_numbers)

    print("== ASSEMBLIES ==")
    for a in report.assemblies:
        status = "NEW" if a.assembly_is_new else "updated"
        print(f"  [{a.system_code}] {a.assembly_desc!r} ({status}, Assembly No {a.assembly_no}) "
              f"<- {a.source_file}: {a.parts_inserted} new parts, {a.parts_updated} updated parts, "
              f"assembly ${a.assembly_total:,.2f} + parts ${a.parts_total:,.2f}")

    if report.system_summaries:
        print()
        print("== COST SUMMARY (recomputed) ==")
        for s in report.system_summaries:
            print(f"  {s.code:<4} {s.name:<40} Material ${s.material:>10,.2f}  Process ${s.process:>10,.2f}  "
                  f"Fastener ${s.fastener:>10,.2f}  Tooling ${s.tooling:>10,.2f}  Total(Extended) ${s.extended:>10,.2f}")
        print(f"  {'GRAND TOTAL':>60} ${report.grand_total:,.2f}")

    if report.issues:
        print()
        print("== ISSUES / WARNINGS ==")
        for issue in report.issues:
            print(f"  ! {issue}")

    if args.report_csv:
        export_report_csv(report, Path(args.report_csv))
        print()
        print(f"Report CSV written to {args.report_csv}")

    print()
    print(f"Wrote {args.out}")

    if any("FAILED" in i for i in report.issues):
        sys.exit(1)


if __name__ == "__main__":
    main()
