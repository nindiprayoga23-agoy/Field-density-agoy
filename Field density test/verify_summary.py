import os
import sys
from openpyxl import Workbook
from calculator import ProctorReference, TestPoint
from excel_handler import import_professional_summary, get_sheet_names

# Add current dir to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

def create_mock_excel(filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tugumulyo"
    
    # Metadata
    ws['B9'] = "CONTRACTOR : WASKITA-BRP, JV (Package-3)"
    ws['C10'] = "Name of Canal : LEMPUING"
    ws['I10'] = "Name of Borrow Area : Tugumulyo"
    
    # Headers
    headers = [
        "No.", "Station", "Station", "Elevation (m)", "Layer", "Tes Hole No.", "DATE", "OMC (%)", "Min.95%", "gamma_d_max", "omega_n (%)", "gamma_d", "Degree", "Average", "Judgment"
    ]
    for col, h in enumerate(headers, 2): # Col B is 2
        ws.cell(row=11, column=col).value = h
        
    # Sample Data (Row 13+)
    data = [
        {"B": 1, "D": "0+846", "E": 21.760, "F": 1, "H": "3-Sep-2024", "K": 1.610, "M": 1.532, "P": "OK"},
        {"B": "", "D": "0+819", "E": 21.776, "F": 1, "H": "3-Sep-2024", "K": 1.610, "M": 1.549, "P": "OK"},
        {"B": "", "D": "0+798", "E": 21.776, "F": 1, "H": "3-Sep-2024", "K": 1.610, "M": 1.536, "P": "OK"},
        {"B": 2, "D": "0+790", "E": 22.022, "F": 2, "H": "3-Sep-2024", "K": 1.610, "M": 1.546, "P": "OK"},
    ]
    
    row = 13
    for d in data:
        ws.cell(row=row, column=2).value = d["B"]
        ws.cell(row=row, column=4).value = d["D"]
        ws.cell(row=row, column=5).value = d["E"]
        ws.cell(row=row, column=6).value = d["F"]
        ws.cell(row=row, column=8).value = d["H"]
        ws.cell(row=row, column=11).value = d["K"]
        ws.cell(row=row, column=13).value = d["M"]
        ws.cell(row=row, column=16).value = d["P"]
        row += 1
        
    wb.save(filepath)
    print(f"Mock Excel created at {filepath}")

def test_parsing(filepath):
    print("\n--- Testing Sheet Detection ---")
    sheets = get_sheet_names(filepath)
    print(f"Sheets: {sheets}")
    
    print("\n--- Testing Professional Summary Import ---")
    pts, proc, info = import_professional_summary(filepath, "Tugumulyo")
    
    print(f"Project: {info['nama_proyek']}")
    print(f"Contractor: {info['kontraktor']}")
    print(f"Location: {info['lokasi']}")
    print(f"Proctor Found: {proc.max_dry_density}")
    print(f"Test Points Found: {len(pts)}")
    
    for i, pt in enumerate(pts, 1):
        print(f"  {i}. {pt.station} | Layer {pt.layer} | gd={pt.dry_density_field:.3f}")

if __name__ == "__main__":
    mock_file = "mock_summary.xlsx"
    create_mock_excel(mock_file)
    test_parsing(mock_file)
