import os
import shutil
import tempfile
from pathlib import Path

import streamlit as st

from bomtools.bom_writer import process_many, export_report_csv

st.set_page_config(page_title="ANU FSAE BOM Updater", layout="centered")
st.title("ANU FSAE BOM Updater")

st.markdown(
    "Upload **one or more source Assembly_Cost workbooks** (each with its own Assembly + Part "
    "sheets) and the **master BOM workbook**. Every source file is routed to the correct "
    "vehicle-system sheet automatically from its own *System* field, so files for different "
    "systems (Brakes, Suspension, ...) can be mixed in one run. All totals — every row, each "
    "sheet's Area Total, and the Cost Summary sheet — are recomputed from scratch every run."
)

# ---------- utils ----------
def save_bytes_to_tmp(data: bytes) -> Path:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(data)
        return Path(tmp.name)

def save_upload_to_tmp(upload) -> Path:
    # Keep the original filename (in its own temp dir, so uploads can't
    # collide) rather than a random tmp*.xlsx name, since it's shown back
    # to the user in the results table and in any warnings/issues.
    d = Path(tempfile.mkdtemp())
    p = d / upload.name
    p.write_bytes(upload.getvalue())
    return p

def ensure_xlsx(path: Path):
    with open(path, "rb") as f:
        head = f.read(2)
    if head != b"PK":
        raise ValueError(f"{path.name} doesn't look like a valid .xlsx (zip)")

# ---------- inputs ----------
src_files = st.file_uploader(
    "1) Source workbook(s): Assembly_Cost_*.xlsx — select as many as you want",
    type=["xlsx"], accept_multiple_files=True,
)
bom_file = st.file_uploader("2) Master BOM: Cost_Report_BOM_automated.xlsx", type=["xlsx"])
out_name = st.text_input("3) Output file name", value="BOM_out.xlsx")

run = st.button("Process files", type="primary", disabled=(not src_files or bom_file is None))

if run:
    src_tmps = []
    bom_tmp = None
    tmp_out_path = None
    try:
        bom_tmp = save_upload_to_tmp(bom_file)
        ensure_xlsx(bom_tmp)
        for f in src_files:
            p = save_upload_to_tmp(f)
            ensure_xlsx(p)
            src_tmps.append((f.name, p))

        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp_out_path = Path(tmp.name)

        with st.spinner(f"Processing {len(src_tmps)} file(s)..."):
            report = process_many([p for _, p in src_tmps], bom_tmp, tmp_out_path)

        st.subheader("Assemblies processed")
        st.dataframe([{
            "Source file": a.source_file,
            "System": a.system_code,
            "Assembly": a.assembly_desc,
            "Assembly No": a.assembly_no,
            "New?": a.assembly_is_new,
            "Parts inserted": a.parts_inserted,
            "Parts updated": a.parts_updated,
            "Assembly $": a.assembly_total,
            "Parts $": a.parts_total,
        } for a in report.assemblies], use_container_width=True)

        if report.system_summaries:
            st.subheader("Cost Summary (recomputed)")
            st.dataframe([{
                "Code": s.code, "System": s.name,
                "Material": s.material, "Process": s.process,
                "Fastener": s.fastener, "Tooling": s.tooling,
                "Total (Extended)": s.extended,
            } for s in report.system_summaries], use_container_width=True)
            st.metric("Grand total vehicle cost", f"${report.grand_total:,.2f}")

        if report.issues:
            st.subheader("Issues / warnings")
            for issue in report.issues:
                st.warning(issue)

        final_out = tmp_out_path.with_name(out_name)
        try:
            os.replace(tmp_out_path, final_out)
        except Exception:
            final_out = tmp_out_path
        out_bytes = final_out.read_bytes()

        csv_path = final_out.with_suffix("").with_suffix(".summary.csv")
        export_report_csv(report, csv_path)
        csv_bytes = csv_path.read_bytes()

        st.success(f"Wrote {final_out.name}")
        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                "Download updated BOM",
                data=out_bytes,
                file_name=final_out.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with col2:
            st.download_button(
                "Download run summary (CSV)",
                data=csv_bytes,
                file_name=csv_path.name,
                mime="text/csv",
            )

        for p in (final_out, csv_path):
            try:
                os.remove(p)
            except Exception:
                pass

    except Exception as e:
        st.error(f"Failed to process files: {e}")
    finally:
        for _, p in src_tmps:
            shutil.rmtree(p.parent, ignore_errors=True)
        if bom_tmp:
            shutil.rmtree(bom_tmp.parent, ignore_errors=True)
        if tmp_out_path:
            try:
                os.remove(tmp_out_path)
            except Exception:
                pass
