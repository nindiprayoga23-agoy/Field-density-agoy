from openpyxl import load_workbook

def verify_fill_down():
    wb = load_workbook("test_fill_down_output.xlsx")
    ws_dash = wb["📊 DASHBOARD"]
    
    # Debug: Print some values from Col B
    print("Checking Col B in Dashboard:")
    found_no = False
    for r in range(1, 200):
        v = ws_dash[f'B{r}'].value
        if v == "No":
            print(f"Found 'No' at row {r}")
            found_no = True
            row_detail = r + 1
            break
    
    if not found_no:
        print("COULD NOT FIND 'No' header in Dashboard Col B")
        return

    # Check for merging at row_detail
    v_merged_no = False
    v_merged_date = False
    for range_ in ws_dash.merged_cells.ranges:
        # col 2 is B, col 3 is C
        if range_.min_col == 2 and range_.min_row == row_detail:
             v_merged_no = True
             print(f"Found Merged Range for No: {range_.coord}")
        if range_.min_col == 3 and range_.min_row == row_detail:
             v_merged_date = True
             print(f"Found Merged Range for Date: {range_.coord}")
             
    print(f"Dashboard Detail Merged No: {v_merged_no}")
    print(f"Dashboard Detail Merged Date: {v_merged_date}")

if __name__ == "__main__":
    verify_fill_down()
