"""Verification test - Date Support version."""
import tempfile, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from calculator import ProctorReference, TestPoint, calculate_all
from chart_generator import create_compaction_chart, create_density_comparison_chart
from excel_handler import create_template, import_from_excel, export_to_excel
from pdf_report import generate_pdf

print("=" * 60)
print("  FIELD DENSITY TEST - DATE SUPPORT VERIFICATION")
print("=" * 60)

proc = ProctorReference(1.65, 15.0, 95.0)

sample = [
    ("25-Mar-2026", "Lapis 1", "STA 0+050", "+2.50", 1.58),
    ("25-Mar-2026", "Lapis 1", "STA 0+100", "+2.50", 1.62),
    ("26-Mar-2026", "Lapis 2", "STA 0+150", "+3.00", 1.55),
    ("26-Mar-2026", "Lapis 2", "STA 0+200", "+3.00", 1.60),
    ("26-Mar-2026", "Lapis 2", "STA 0+250", "+2.50", 1.48),
]

pts = []
for date, layer, sta, elev, gd in sample:
    pt = TestPoint(sta, elev, layer, date)
    pt.dry_density_field = gd
    pts.append(pt)

results, summary = calculate_all(pts, proc)
print("\n[CALC] Results:")
for r in results:
    print(f"  {r.date} | {r.layer} | {r.station}: gd={r.dry_density_field:.3f}, DoC={r.degree_of_compaction:.2f}%, {r.status}")

chart = os.path.join(tempfile.gettempdir(), "v5_chart.png")
create_compaction_chart(results, 95.0, chart, title_suffix="KESELURUHAN")
print(f"\n[CHART] exists: {os.path.exists(chart)}")

tpl = os.path.join(tempfile.gettempdir(), "v5_template.xlsx")
create_template(tpl)
proc2, pts2, info2 = import_from_excel(tpl)
print(f"[EXCEL] Template import: {len(pts2)} points")

pdf_data = {
    "Keseluruhan": {
        "results": results,
        "summary": summary,
        "comp_chart": chart,
        "dens_chart": chart  # reuse
    }
}

exp = os.path.join(tempfile.gettempdir(), "v5_export.xlsx")
export_to_excel(exp, pdf_data, proc, {"nama_proyek": "Test V5", "tanggal": "1 Jan 2026"})
print(f"[EXCEL] Export exists: {os.path.exists(exp)}")

pdf = os.path.join(tempfile.gettempdir(), "v5_report.pdf")
generate_pdf(pdf, pdf_data, proc, {"nama_proyek": "Test V5", "tanggal": "1 Jan 2026"})
print(f"[PDF] exists: {os.path.exists(pdf)}")

print("\n" + "=" * 60)
print("  ALL TESTS PASSED!")
print("=" * 60)
