import os
from calculator import ProctorReference, TestPoint, calculate_test_point
from excel_handler import export_to_excel

def test_fill_down_and_dashboard():
    filepath = "test_fill_down_output.xlsx"
    proctor = ProctorReference(1.65, 15.0, 95.0)
    
    project_info = {
        "nama_proyek": "TEST FILL DOWN",
        "lokasi": "LOC",
        "kontraktor": "WASKITA",
        "tanggal": "21-Apr-2026",
        "sumber_borrow": "Q"
    }
    
    def create_pt(date, layer, patok, station, gd_field):
        pt = TestPoint(date=date, layer=layer, patok=patok, station=station)
        pt.dry_density_field = gd_field
        return pt

    # Data with intentional blanks
    test_points = [
        create_pt("2024-08-04", "1", "S84-S85", "4+895", 1.604),
        create_pt("", "", "", "4+925", 1.593), # Should fill 2024-08-04, 1, S84-S85
        create_pt("", "", "", "4+952", 1.596), # Should fill 2024-08-04, 1, S84-S85
        create_pt("2024-08-05", "1", "S86", "5+000", 1.620), 
    ]
    
    results = [calculate_test_point(tp, proctor) for tp in test_points]
    
    # Simple summary calc for test
    pass_cnt = sum(1 for r in results if "PASS" in r.status)
    export_data_package = {
        "Keseluruhan": {
            "results": results,
            "summary": {
                "total_points": len(results),
                "pass_count": pass_cnt,
                "fail_count": len(results) - pass_cnt,
                "pass_rate": (pass_cnt / len(results)) * 100,
                "avg_dry_density": 1.603,
                "avg_compaction": 96.0
            }
        }
    }
    
    export_to_excel(filepath, export_data_package, proctor, project_info)
    print(f"Exported to {filepath}")

if __name__ == "__main__":
    test_fill_down_and_dashboard()
