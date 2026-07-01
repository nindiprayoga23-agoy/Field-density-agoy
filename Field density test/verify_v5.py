import sys
from openpyxl import load_workbook

# Set UTF-8 for output
sys.stdout.reconfigure(encoding='utf-8')

def verify_v5():
    wb = load_workbook("test_fill_down_output.xlsx")
    ws = wb["📊 DASHBOARD"]
    
    row_no = 0
    for r in range(1, 100):
        if ws[f'B{r}'].value == "No":
            row_no = r
            break
            
    if row_no:
        print(f"Header 'No' found at row {row_no}")
        data_row = row_no + 1
        # Check merges starting at data_row
        for range_ in ws.merged_cells.ranges:
            if range_.min_col == 2 and range_.min_row == data_row:
                 print(f"B{data_row} is merged: {range_.coord}")
            if range_.min_col == 3 and range_.min_row == data_row:
                 print(f"C{data_row} is merged: {range_.coord}")
    else:
        print("Header 'No' still not found in first 100 rows of Col B")

if __name__ == "__main__":
    verify_v5()
