from openpyxl import load_workbook

def verify_fill_down():
    wb = load_workbook("test_fill_down_output.xlsx")
    ws_dash = wb["📊 DASHBOARD"]
    
    # 1. Check Propagation in Summary By Date
    # Find "RINGKASAN PER TANGGAL"
    row_date_summary = 0
    for r in range(1, 100):
        if ws_dash[f'C{r}'].value == "RINGKASAN PER TANGGAL":
            row_date_summary = r + 2 # First data row of pivot
            break
    
    if row_date_summary:
        date_val = ws_dash[f'B{row_date_summary}'].value
        count_val = ws_dash[f'E{row_date_summary}'].value
        print(f"Date Summary: {date_val}, Count: {count_val}")
        # Expected: 2024-08-04, Count: 3
        
    # 2. Check Dashboard Detail Merging
    # Find Section 6 Header
    row_detail = 0
    for r in range(row_date_summary, 200):
        if ws_dash[f'B{r}'].value == "No" and ws_dash[f'C{r}'].value == "Tanggal":
            row_detail = r + 1 # First data row
            break
            
    if row_detail:
        # Check if B, C, D, E are merged vertically for rows row_detail to row_detail+2
        v_merged_no = False
        v_merged_date = False
        for range_ in ws_dash.merged_cells.ranges:
            if range_.min_col == 2 and range_.min_row == row_detail and range_.max_row == row_detail+2:
                v_merged_no = True
            if range_.min_col == 3 and range_.min_row == row_detail and range_.max_row == row_detail+2:
                v_merged_date = True
        print(f"Dashboard Detail Merged No: {v_merged_no}")
        print(f"Dashboard Detail Merged Date: {v_merged_date}")

    # 3. Check Keseluruhan Sheet Merging
    ws_res = wb["Keseluruhan"]
    v_merged_date_res = False
    for range_ in ws_res.merged_cells.ranges:
        if range_.min_col == 2 and range_.max_row > range_.min_row:
             v_merged_date_res = True
    print(f"Report Vertical Merged Date: {v_merged_date_res}")

if __name__ == "__main__":
    verify_fill_down()
