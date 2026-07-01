import excel_handler
from calculator import ProctorReference, TestPoint, calculate_test_point

print("Testing excel template...")
excel_handler.create_template("mock_dark_template.xlsx")

print("Testing excel export...")
p = ProctorReference(max_dry_density=1.65, omc=15.0, specification=95.0)

t1 = TestPoint()
t1.layer = "Lapis 1"
t1.patok = "P-1"
t1.station = "Sta 1+000"
t1.elevation = "+23.50"
t1.dry_density_field = 1.62
t1.date = "2026-04-10"
calculate_test_point(t1, p)

t2 = TestPoint()
t2.layer = "Lapis 1"
t2.patok = "P-2"
t2.station = "Sta 1+050"
t2.elevation = "+23.55"
t2.dry_density_field = 1.55
t2.date = "2026-04-10"
calculate_test_point(t2, p)

summary = {
    "total_points": 2,
    "pass_count": 1,
    "fail_count": 1,
    "pass_rate": 50.0,
    "avg_dry_density": 1.585,
    "avg_compaction": (1.62/1.65*100 + 1.55/1.65*100)/2,
    "min_compaction": 1.55/1.65*100,
    "max_compaction": 1.62/1.65*100
}

package = {
    "Lapis 1": {
        "results": [t1, t2],
        "summary": summary
    }
}
project_info = {
    "nama_proyek": "Proyek Test Dark Mode",
    "lokasi": "Jakarta",
    "kontraktor": "PT. Gelap Gulita",
    "tanggal": "10-Apr-2026",
    "sumber_borrow": "Quarry X"
}

excel_handler.export_to_excel("mock_dark_export.xlsx", package, p, project_info)
print("Done!")
