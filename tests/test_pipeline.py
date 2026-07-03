# tests/test_pipeline.py
"""
End-to-end tests against the real sample workbooks in samples/ and data/.
Never touches the checked-in files — always copies to a temp dir first.
"""
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from bomtools.bom_writer import process_many  # noqa: E402

ANTI_ROLL_BAR = ROOT / "samples" / "Assembly_Cost_Anti_Roll_Bar-2.xlsx"
PEDAL_BOX = ROOT / "samples" / "OLD Assembly_Cost_Pedal_Box.xlsx"
MASTER_BOM = ROOT / "data" / "Cost_Report_BOM_automated.xlsx"


@pytest.fixture
def bom_copy(tmp_path):
    dst = tmp_path / "bom_working_copy.xlsx"
    shutil.copy(MASTER_BOM, dst)
    return dst


def _find_row(ws, desc_col, desc_value, max_row):
    for r in range(1, max_row + 1):
        if str(ws.cell(row=r, column=desc_col).value or "").strip().lower() == desc_value.lower():
            return r
    return None


def test_two_files_route_to_correct_systems(bom_copy, tmp_path):
    out = tmp_path / "out.xlsx"
    report = process_many([ANTI_ROLL_BAR, PEDAL_BOX], bom_copy, out)

    assert not any("FAILED" in i for i in report.issues), report.issues
    assert len(report.assemblies) == 2

    by_desc = {a.assembly_desc: a for a in report.assemblies}
    arb = by_desc["Anti Roll Bar"]
    pb = by_desc["Pedal Box"]

    assert arb.system_code == "SU"
    assert arb.sheet_name == "SU - BOM"
    assert arb.assembly_is_new is True
    assert arb.parts_inserted == 5

    assert pb.system_code == "BR"
    assert pb.sheet_name == "BR - BOM"
    assert pb.assembly_is_new is True
    assert pb.parts_inserted == 26  # Part 1 + Part 12..36

    wb = load_workbook(out, data_only=True)

    # --- SU - BOM: Anti Roll Bar assembly row ---
    su = wb["SU - BOM"]
    idx = {"assembly_desc": 9, "material": 11, "process": 12, "fastener": 13,
           "tooling": 14, "total": 15, "level": 5, "part_no": 6, "assembly_no": 4}
    arb_row = _find_row(su, idx["assembly_desc"], "Anti Roll Bar", su.max_row)
    assert arb_row is not None
    assert su.cell(row=arb_row, column=idx["level"]).value == 1
    assert su.cell(row=arb_row, column=idx["part_no"]).value == "000"
    # SU - BOM ships with a pre-existing orphan row (Assembly No "01", blank
    # description — a template leftover); the writer must not collide with
    # its number, so the first real assembly becomes "02".
    assert su.cell(row=arb_row, column=idx["assembly_no"]).value == "02"
    assert su.cell(row=arb_row, column=idx["material"]).value == pytest.approx(57.88, abs=0.01)
    assert su.cell(row=arb_row, column=idx["total"]).value == pytest.approx(60.55, abs=0.01)

    # Part rows must NOT all collapse to the same "[Enter Details Here]" placeholder text.
    part_desc_col = 10
    descs = set()
    for r in range(arb_row + 1, arb_row + 6):
        d = su.cell(row=r, column=part_desc_col).value
        assert d and "[" not in d
        descs.add(d)
    assert descs == {"Torsion bar", "Base mount", "Carrier", "Torsion arm", "Push rod"}

    # --- BR - BOM: Pedal Box gets assembly number 11 (10 legacy assemblies already used 01-10) ---
    br = wb["BR - BOM"]
    pb_row = _find_row(br, idx["assembly_desc"], "Pedal Box", br.max_row)
    assert pb_row is not None
    assert br.cell(row=pb_row, column=idx["assembly_no"]).value == "11"
    assert br.cell(row=pb_row, column=idx["level"]).value == 1

    # Pre-existing legacy assembly must be untouched.
    rotors_row = _find_row(br, idx["assembly_desc"], "Brake Rotors", br.max_row)
    assert rotors_row is not None
    assert br.cell(row=rotors_row, column=idx["assembly_no"]).value == "01"

    # Assembly/Part Number must be a real computed code, not blank or #REF!
    # (this requires correctly finding "Vehicle Entry Number"/"Year" in the
    # Details sheet, where the value sits two columns after the label).
    apn_col = 8
    apn = su.cell(row=arb_row, column=apn_col).value
    assert apn and apn.startswith("E999-"), apn

    # No sheet anywhere in the workbook should still show a broken formula.
    for ws_name in wb.sheetnames:
        s = wb[ws_name]
        for r in range(1, min(s.max_row, 200) + 1):
            for c in range(1, min(s.max_column, 20) + 1):
                assert s.cell(row=r, column=c).value != "#REF!", f"{ws_name}!{r},{c} still has #REF!"

    # --- Cost Summary must reflect both systems ---
    cs = wb["Cost Summary"]
    cs_vals = {}
    for r in range(1, cs.max_row + 1):
        code = cs.cell(row=r, column=2).value
        if code in ("BR", "SU"):
            cs_vals[code] = {
                "material": cs.cell(row=r, column=4).value,
                "total": cs.cell(row=r, column=12).value,
            }
    # SU Area Total = the assembly's own raw-materials line (60.55, qty 1)
    # PLUS every individual part's own extended cost (part total x part qty):
    # 1.19x1 + 3.52x1 + 1.71x2 + 5.96x1 + 20.14x1 = 34.23 -> 60.55+34.23=94.78
    assert cs_vals["SU"]["total"] == pytest.approx(94.78, abs=0.01)
    assert cs_vals["BR"]["total"] is not None and cs_vals["BR"]["total"] > 0
    for r in range(1, cs.max_row + 1):
        for c in range(1, cs.max_column + 1):
            v = cs.cell(row=r, column=c).value
            assert v != "#REF!", f"Cost Summary still has #REF! at row {r} col {c}"


def test_rerun_is_idempotent(bom_copy, tmp_path):
    out1 = tmp_path / "out1.xlsx"
    report1 = process_many([ANTI_ROLL_BAR], bom_copy, out1)
    assert report1.assemblies[0].parts_inserted == 5
    assert report1.assemblies[0].parts_updated == 0

    out2 = tmp_path / "out2.xlsx"
    report2 = process_many([ANTI_ROLL_BAR], out1, out2)
    assert report2.assemblies[0].parts_inserted == 0
    assert report2.assemblies[0].parts_updated == 5
    assert report2.assemblies[0].assembly_is_new is False

    wb1 = load_workbook(out1, data_only=True)
    wb2 = load_workbook(out2, data_only=True)
    su1, su2 = wb1["SU - BOM"], wb2["SU - BOM"]
    assert su1.max_row == su2.max_row  # re-running must not add duplicate rows


def test_part_filter_processes_only_requested_parts(bom_copy, tmp_path):
    out = tmp_path / "out.xlsx"
    report = process_many([ANTI_ROLL_BAR], bom_copy, out, part_numbers=[1, 2])
    assert report.assemblies[0].parts_inserted == 2


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
