from openpyxl import load_workbook

def verify_excel():
    wb = load_workbook("test_merged_output.xlsx")
    
    # 1. Verify DASHBOARD
    ws_dash = wb["📊 DASHBOARD"]
    # Section 5 headers start around row 49 (in my previous run index) 
    # Let's find "RINGKASAN PER TANGGAL"
    found_row = 0
    for r in range(1, 100):
        if ws_dash[f'C{r}'].value == "RINGKASAN PER TANGGAL":
            found_row = r + 1 # Header row
            break
            
    if found_row:
        # Check if B, C, D are merged in header
        merged = False
        for range_ in ws_dash.merged_cells.ranges:
            if range_.min_row == found_row and range_.min_col == 2 and range_.max_col == 4:
                merged = True
                break
        print(f"Dashboard Header Merged (B-D): {merged}")
        
    # 2. Verify Keseluruhan Sheet
    ws_res = wb["Keseluruhan"]
    # Check vertical merging for Date (Col 2) and Patok (Col 4)
    v_merged_date = False
    v_merged_patok = False
    for range_ in ws_res.merged_cells.ranges:
        if range_.min_col == 2 and range_.max_row > range_.min_row:
             v_merged_date = True
        if range_.min_col == 4 and range_.max_row > range_.min_row:
             v_merged_patok = True
             
    print(f"Report Vertical Merged Date: {v_merged_date}")
    print(f"Report Vertical Merged Patok: {v_merged_patok}")

if __name__ == "__main__":
    verify_excel()
