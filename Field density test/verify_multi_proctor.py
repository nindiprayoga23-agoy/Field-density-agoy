import os
import sys
from openpyxl import Workbook
from calculator import ProctorReference, TestPoint, calculate_all
from excel_handler import import_professional_summary

# Add current dir to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

def create_mixed_proctor_excel(filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mixed"
    
    # Metadata (Row 9-10)
    ws['B9'] = "CONTRACTOR : TEST"
    ws['C10'] = "Project : MULTI"
    
    # Headers (Row 11)
    # Col B: No, Col C: Patok, Col D: Station, Col E: Elevation, Col F: Layer, Col H: Date, Col K: gamma_d_max, Col M: gamma_d_field
    headers = {2:"No", 3:"Patok", 4:"Station", 5:"Elevation", 6:"Layer", 8:"Date", 11:"gd_max", 13:"gd_field"}
    for col, text in headers.items():
        ws.cell(row=11, column=col).value = text
        
    # Data (Row 13+)
    # Row 13-14: Proctor 1.61
    # Row 15-16: Proctor 1.65 (New Proctor!)
    data = [
        {"B": 1, "D": "0+100", "F": "Lapis 1", "K": 1.610, "M": 1.550}, # DoC ~96.3% (PASS if spec 95)
        {"B": 2, "D": "0+200", "F": "Lapis 1", "K": None,  "M": 1.500}, # Should use 1.610 -> ~93.2% (FAIL)
        {"B": 3, "D": "0+300", "F": "Lapis 1", "K": 1.650, "M": 1.570}, # DoC ~95.1% (PASS)
        {"B": 4, "D": "0+400", "F": "Lapis 1", "K": None,  "M": 1.560}, # Should use 1.650 -> ~94.5% (FAIL)
    ]
    
    row = 13
    for d in data:
        ws.cell(row=row, column=2).value = d["B"]
        ws.cell(row=row, column=4).value = d["D"]
        ws.cell(row=row, column=6).value = d["F"]
        ws.cell(row=row, column=11).value = d["K"]
        ws.cell(row=row, column=13).value = d["M"]
        row += 1
        
    wb.save(filepath)
    print(f"Mock Mixed Excel created at {filepath}")

def test_multi_proctor(filepath):
    pts, proc, info = import_professional_summary(filepath, "Mixed")
    
    # Check if points have correct refs
    expected_refs = [1.61, 1.61, 1.65, 1.65]
    for i, pt in enumerate(pts):
        print(f"Point {i+1} ({pt.station}): Ref={pt.max_dry_density_ref}")
        if pt.max_dry_density_ref != expected_refs[i]:
            print(f"ERROR: Expected {expected_refs[i]}, got {pt.max_dry_density_ref}")
            
    # Calculate
    results, summary = calculate_all(pts, proc)
    
    print("\n--- Results ---")
    for r in results:
        print(f"  STA {r.station} | gd={r.dry_density_field:.3f} | ref={r.max_dry_density_ref or 'GLOBAL'} | DoC={r.degree_of_compaction:.2f}% | Status={r.status}")

if __name__ == "__main__":
    mock_file = "mock_multi_proctor.xlsx"
    create_mixed_proctor_excel(mock_file)
    test_multi_proctor(mock_file)
    os.remove(mock_file)
