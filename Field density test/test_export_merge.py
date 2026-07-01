import os
import sys
from datetime import datetime
from calculator import ProctorReference, TestPoint, calculate_test_point
from excel_handler import export_to_excel

def test_merges():
    filepath = "test_merged_output.xlsx"
    proctor = ProctorReference(1.65, 15.0, 95.0)
    
    project_info = {
        "nama_proyek": "PROYEK TOL BECAKAYU",
        "lokasi": "BEKASI",
        "kontraktor": "WASKITA KARYA",
        "tanggal": "21-Apr-2026",
        "sumber_borrow": "QUARRY A"
    }
    
    # helper to create pt
    def create_pt(date, layer, patok, station, elev, gd_field):
        pt = TestPoint(date=date, layer=layer, patok=patok, station=station, elevation=elev)
        pt.dry_density_field = gd_field
        return pt

    test_points = [
        # Date 1, Patok A
        create_pt("21-Mar-2026", "Lapis 1", "A1", "0+100", "10.0", 1.58),
        create_pt("21-Mar-2026", "Lapis 1", "A1", "0+120", "10.1", 1.60),
        create_pt("21-Mar-2026", "Lapis 1", "A1", "0+140", "10.2", 1.55),
        
        # Date 1, Patok B
        create_pt("21-Mar-2026", "Lapis 2", "B2", "0+200", "11.0", 1.62),
        create_pt("21-Mar-2026", "Lapis 2", "B2", "0+220", "11.1", 1.59),
        
        # Date 2, Patok C
        create_pt("22-Mar-2026", "Lapis 1", "C3", "0+300", "10.5", 1.48),
    ]
    
    # Calculate results
    results = []
    for tp in test_points:
        results.append(calculate_test_point(tp, proctor))
        
    # Prepare package
    export_data_package = {
        "Keseluruhan": {
            "results": results,
            "summary": {
                "total_points": 6,
                "pass_count": 5,
                "fail_count": 1,
                "pass_rate": 83.3,
                "avg_dry_density": 1.57,
                "avg_compaction": 95.2,
                "min_compaction": 89.7,
                "max_compaction": 97.0
            }
        },
        "Lapis 1": {
            "results": [r for r in results if r.layer == "Lapis 1"],
            "summary": {"total_points": 4, "pass_rate": 75.0} # simplified
        }
    }
    
    export_to_excel(filepath, export_data_package, proctor, project_info)
    print(f"Exported to {filepath}")

if __name__ == "__main__":
    test_merges()
