import os
import sys
from openpyxl import Workbook
from calculator import ProctorReference, TestPoint
from excel_handler import import_professional_summary, export_to_excel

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
        "No.", "Patok", "Station", "Elevation (m)", "Layer", "Tes Hole No.", "DATE", "OMC (%)", "Min.95%", "gamma_d_max", "omega_n (%)", "gamma_d", "Degree", "Average", "Judgment"
    ]
    for col, h in enumerate(headers, 2): # Col B is 2
        ws.cell(row=11, column=col).value = h
        
    # Sample Data (Row 13+)
    data = [
        {"B": 1, "C": "H16-H17", "D": "0+846", "E": 21.760, "F": 1, "H": "2024-09-03 12:34:56", "K": 1.610, "M": 1.532, "P": "OK"},
    ]
    
    row = 13
    for d in data:
        ws.cell(row=row, column=2).value = d["B"]
        ws.cell(row=row, column=3).value = d["C"] # Patok
        ws.cell(row=row, column=4).value = d["D"]
        ws.cell(row=row, column=5).value = d["E"]
        ws.cell(row=row, column=6).value = d["F"]
        ws.cell(row=row, column=8).value = d["H"] # Date with time
        ws.cell(row=row, column=11).value = d["K"]
        ws.cell(row=row, column=13).value = d["M"]
        ws.cell(row=row, column=16).value = d["P"]
        row += 1
        
    wb.save(filepath)
    print(f"Mock Excel created at {filepath}")

def test_parsing_and_export(filepath):
    print("\n--- Testing Professional Summary Import (with Patok) ---")
    pts, proc, info = import_professional_summary(filepath, "Tugumulyo")
    
    print(f"Patok Found: {pts[0].patok}")
    print(f"Date Found: {pts[0].date}")
    
    print("\n--- Testing Export (Date Cleaning) ---")
    # Mock result package
    from calculator import calculate_test_point
    results = [calculate_test_point(pt, proc) for pt in pts]
    from calculator import calculate_all
    _, summary = calculate_all(pts, proc)
    
    export_pkg = {
        "Tugumulyo": {
            "results": results,
            "summary": summary
        }
    }
    
    export_fp = "test_export_cleaned.xlsx"
    export_to_excel(export_fp, export_pkg, proc, info)
    print(f"Export created at {export_fp}")
    
    from openpyxl import load_workbook
    wb = load_workbook(export_fp, data_only=True)
    ws = wb.active
    # Row 13 (data start) Col B is Tanggal
    date_val = ws.cell(row=13, column=2).value
    print(f"Exported Date Value (Column B): {date_val}")
    
    headers = [ws.cell(row=12, column=c).value for c in range(1, 6)]
    print(f"Exported Headers (A-E): {headers}")

if __name__ == "__main__":
    mock_file = "mock_patok.xlsx"
    create_mock_excel(mock_file)
    test_parsing_and_export(mock_file)
    # cleanup
    os.remove(mock_file)
    os.remove("test_export_cleaned.xlsx")
