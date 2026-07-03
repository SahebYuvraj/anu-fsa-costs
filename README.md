# ANU FSAE Cost BOM Tools

Populates the ANU Formula Sports team's official FSAE Cost Report BOM
(`data/Cost_Report_BOM_automated.xlsx`) from any number of per-assembly cost
workbooks (`Assembly_Cost_<Name>.xlsx`). Each source file is routed to the
correct vehicle-system sheet automatically, and every total — per row, per
sheet, and the Cost Summary sheet's grand total — is recomputed from
scratch on every run, so the BOM never depends on Excel formulas having
recalculated correctly.

## Project layout

```
anu-fsa-costs/
├── bomtools/          # the library: extraction, routing, and BOM-writing logic
├── scripts/           # command-line entry points (thin wrappers around bomtools)
├── app.py             # Streamlit UI — the easiest way to run this day-to-day
├── tests/             # pytest suite, runs against samples/ + data/
├── samples/           # example source workbooks (also used as test fixtures)
├── data/              # the team's real working files (master BOM, official template)
├── archive/           # superseded outputs, one-off debug scripts, and unrelated files
├── requirements.txt
└── README.md
```

- **`bomtools/`** is a plain importable package (`from bomtools import process_many`).
  It has no CLI or UI logic of its own — `scripts/` and `app.py` are both thin
  callers of the same underlying `process_many()` function, so the CLI and
  the UI can never drift apart in behavior.
- **`data/`** holds files you actively work with. Nothing in this repo ever
  writes into a file passed in as input — every tool takes a separate
  `--out`/output filename, so your master BOM is never overwritten in place.
- **`archive/`** holds things kept for reference but not part of the pipeline:
  a stale prior BOM output, two debug CSVs from an earlier (buggier) ad-hoc
  scan, some early one-off probe scripts, and two files unrelated to this
  project entirely (`Book1.xlsx`, a team roster; `gla.py`, a battery-emissions
  chart) that were sitting in the repo root before this cleanup.

## Setup

```bash
pip install -r requirements.txt
```

If your default `python3`/`pip3` doesn't have `openpyxl`/`streamlit` available
(common if you also have an Anaconda install), point at that Python
explicitly, e.g. `/opt/anaconda3/bin/pip install -r requirements.txt` and run
everything below with `/opt/anaconda3/bin/python3` instead of `python3`.

## Usage

### Streamlit UI (recommended)

```bash
streamlit run app.py
```

Upload one or more `Assembly_Cost_*.xlsx` files, upload the master BOM,
click **Process files**. You'll see a table of what was inserted/updated per
assembly, the recomputed Cost Summary, any warnings (e.g. a source file with
a broken formula), and download buttons for the updated BOM and a CSV report.

### Command line — batch import (many files at once)

```bash
python scripts/cli_multi.py \
  --src "samples/Assembly_Cost_Anti_Roll_Bar-2.xlsx" \
  --src "samples/OLD Assembly_Cost_Pedal_Box.xlsx" \
  --bom "data/Cost_Report_BOM_automated.xlsx" \
  --out "BOM_out.xlsx" \
  --report-csv "run_summary.csv"
```

- Repeat `--src` for as many files as you want, or use `--src-glob "samples/Assembly_Cost_*.xlsx"`.
- `--bom` is read-only input; `--out` must be a different filename.
- `--parts 1,3,5` restricts to specific part numbers, but only when a single `--src` is given.
- Re-running with the same files is safe — it updates existing rows in place rather than duplicating them.

### Other command-line tools (read-only inspection)

| Script | Purpose |
|---|---|
| `scripts/cli_meta.py --file <src.xlsx>` | Print the Assembly sheet's System/Assembly/Revision/Qty metadata |
| `scripts/cli_asm_only.py --file <src.xlsx>` | Print the assembly-level Parts/Process/Fastener/Tooling subtotals |
| `scripts/cli_part.py --file <src.xlsx> --part N` | Print one Part sheet's subtotals |
| `scripts/cli_all_parts.py --file <src.xlsx>` | Print every part's subtotals in one table |
| `scripts/cli_write_pair.py` / `scripts/cli_bulk.py` | Older single-file writers, kept for compatibility — prefer `cli_multi.py` |

## How it works

- **Routing:** every vehicle-system sheet (`BR - BOM`, `SU - BOM`, ...) has an
  identical column layout, so which sheet a source file belongs on can only
  come from its own `System` field (e.g. `"BR - Brake System"` or bare
  `"SU"`) — see `bomtools/system_routing.py`. The BOM workbook's own `Cost
  Summary` sheet is read as the authoritative code → full-name mapping.
- **Row reuse over insertion:** these sheets ship with many pre-formatted
  blank rows before their "Area Total" row. New assemblies/parts fill those
  in first; `insert_rows` (which shifts the Area Total down) is only used
  once they're exhausted.
- **Assembly No. vs. Level:** "Assembly No." (e.g. `01`, `02`) auto-increments
  per distinct assembly within a system sheet; "Level" is always `1` for the
  assembly row and `2` for its parts. There's no `--level` flag to set —
  earlier versions of this tool had one, but it was based on a
  misunderstanding of what "Level" means in this template.
- **No formulas for totals:** `openpyxl` doesn't recalculate formulas or fix
  up cross-sheet references when rows are inserted, which is how the
  original workbook ended up with `#REF!` in most of its Cost Summary rows.
  Every cost figure this tool writes (row Total/Extended Cost, each sheet's
  Area Total, the whole Cost Summary sheet) is computed directly in Python
  and written as a plain value on every run, so correctness never depends on
  Excel recalculating anything.
- **Broken source data is surfaced, not hidden:** if a source file's own
  Sub Total cell is a cached `#REF!`/`#VALUE!` error, it's reported as a
  warning ("cost likely understated") instead of being silently treated as
  zero.

## Testing

```bash
pytest tests/ -v
```

Runs the full pipeline against the real files in `samples/` and `data/`,
copied to a temp directory first — nothing under version control is ever
modified by the test suite.
