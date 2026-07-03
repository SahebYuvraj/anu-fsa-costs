"""
bomtools — reads FSAE "Assembly_Cost_*.xlsx" source workbooks and populates
the master FSAE Cost Report BOM: automatic vehicle-system routing, correct
Assembly No./Level assignment, and every total recomputed as a plain value
so the Cost Summary sheet is always internally consistent.

Typical usage:

    from bomtools import process_many

    report = process_many(
        src_paths=["Assembly_Cost_Anti_Roll_Bar-2.xlsx", "Assembly_Cost_Pedal_Box.xlsx"],
        bom_path="Cost_Report_BOM_automated.xlsx",
        out_path="BOM_out.xlsx",
    )
"""
from .bom_writer import process_many, export_report_csv, upsert_assembly_and_part, upsert_assembly_and_all_parts
from .models import RunReport, AssemblyRunResult, SystemSummary

__all__ = [
    "process_many",
    "export_report_csv",
    "upsert_assembly_and_part",
    "upsert_assembly_and_all_parts",
    "RunReport",
    "AssemblyRunResult",
    "SystemSummary",
]
